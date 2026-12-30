#!/usr/bin/env python3
"""快手（港交所 1024）個股模型 v0.2：命題（原型 A，按廣告計價）＋營收分類（線上營銷、直播、其他服務）＋可靈 AI 增量項 → 損益 → DCF／P/S 主腿 → 目標價（港元）。

用法：
  python3 software_ai/kuaishou/build_kuaishou.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_kuaishou.py 逐案整本重算用）
本版未預設投資觀點（工作單 G 節）。金額＝百萬人民幣（IFRS，會計年度＝曆年），每股值先以人民幣算、再以 In 頁港元兌人民幣轉為港元；除非另註。歷史數字取自 facts_kuaishou.py（同一份資料寫出 data/facts_kuaishou.csv）。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_kuaishou as FN  # noqa: E402

VER = "0.4"
PXDATE = FN.PXDATE            # 現價日＝data/px/closes_<日期>.csv 的價格日（G14：不寫死）
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 2)   # 財報實績：最新季度為 3Q26（2026-11-19 發布，v0.1 已含）；截至 2026-12-02 無新季度實績
BUILDDATE = datetime.date(2026, 12, 29)
FYE26 = datetime.date(2026, 12, 31)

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
            OVR[k] = datetime.date.fromisoformat(v)   # 日期型輸入（供影響拆解整本重算用）

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
SNAP = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKV = SNAP["source"]["version"]
TKI = SNAP["items"]
RMG = FN.RMG     # software_ai/data/relmult_hist/out/kuaishou.json（方法 v2）groups.all，建置時直接讀
PSP = FN.PSP     # software_ai/data/relmult_hist/out/peer_ps_<現價日>_kuaishou.json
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
QD = FN.QDATA
def qsum(k, a, b): return sum(QD[k][a:b])
TTM = lambda k: qsum(k, 4, 8)                 # 4Q25–3Q26
FY25 = lambda k: qsum(k, 1, 5)                # 1Q25–4Q25
def ebx(a, b): return (qsum("oi", a, b) - qsum("ogain", a, b) + qsum("dep", a, b) + qsum("amort", a, b)) / qsum("rev", a, b)
M_TTM, M_Q3, M_FY25, M_9M = ebx(4, 8), ebx(7, 8), ebx(1, 5), ebx(5, 8)
YOY3 = {k: QD[k][7] / QD[k][3] - 1 for k in ("oms", "ls")}
core = [a - (b or 0) for a, b in zip(QD["os"], QD["kling"])]
K_Q3_BASE = 850
core_q3 = QD["os"][7] - K_Q3_BASE
core_q3_25 = QD["os"][3] - QD["kling"][3]
YOY3["osc"] = core_q3 / core_q3_25 - 1
def hold_g(k, gq4):
    """FY2027 以 3Q26 水準持平（3Q26 × FY2025 ÷ 3Q25）相對 FY2026E 的增減。"""
    if k == "osc":
        fy25 = QD["os"][1] + QD["os"][2] + QD["os"][3] + QD["os"][4] - 1100
        q3_26, q3_25 = QD["os"][7] - K_Q3_BASE, QD["os"][3] - QD["kling"][3]
        q4_25 = QD["os"][4] - QD["kling"][4]
        fy26 = QD["os"][5] + QD["os"][6] + QD["os"][7] + QD["os"][4] * 0 - (QD["kling"][5] + QD["kling"][6] + K_Q3_BASE) + q4_25 * (1 + gq4)
        return q3_26 * fy25 / q3_25 / fy26 - 1
    fy25 = FY25(k)
    fy26 = QD[k][5] + QD[k][6] + QD[k][7] + QD[k][4] * (1 + gq4)
    return QD[k][7] * fy25 / QD[k][3] / fy26 - 1
HG = {k: hold_g(k, YOY3[k]) for k in ("oms", "ls", "osc")}
TAX_TTM = TTM("tax") / TTM("pbt")
FINBASE = 27591 + 17438 + 7918 + 47137 + 28893
OG_Y = TTM("ogain") / FINBASE
FIN_NET = TTM("fin") + TTM("eqm")
SBC_PCT = TTM("sbc") / TTM("rev")
DA_Q3 = QD["dep"][7] + QD["amort"][7]
COGS_PCT = TTM("cogs") / TTM("rev")

# =====================================================================================
# In 頁
# =====================================================================================
IN = S["In"]
INR = {}
IN_ROWS = []


def sec(title):
    IN_ROWS.append(("#", title))


# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, label, unit, lo, base, hi, tag, src, note="", fmt=None):
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def sg(key):  # 單點事實（facts_kuaishou.SINGLE）
    return FN.SINGLE[key]


SNAPSRC = "data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6，import_tokenomics.py --check 通過）"
D3, D2, D1 = FN.DECK["3Q26"], FN.DECK["2Q26"], FN.DECK["1Q26"]
# Q 頁列號（先於 In 頁決定，In 公式引用）
QKEYS_ORDER = ["rev", "oms", "ls", "os", "kling", "os_core", "cogs", "oi", "ogain", "ebit_x", "dep", "amort", "da", "ebitda_x", "fin", "eqm", "pbt", "tax", "ni", "sbc", "dau"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW

sec("A. 日期、現價、股數與資產負債")
inp("data_date", "資料截止日（最新財報＝3Q26，2026-11-19 發布；截至 2026-12-02 無新季度實績）", "日期", None, DATADATE, None, "Derived", "最新季度實績 3Q26 擷取日 2026-11-29；2026-12-02 前查無新季度實績（G14 第 5 點）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"software_ai/data/px/closes_{FN.PX.DATE}.csv 價格日（Yahoo Finance 日線收盤）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "3Q26 資產負債表日；北京可靈 2026-10-30 增資款（現金流入與贖回負債同額）不另加，見 README")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "曆年制")
inp("px", f"現價（{PXD} 收盤，港元）", "港元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利）；單一來源；建置時讀資料檔、不寫死", "0.00")
inp("fxh", f"港元兌人民幣（1 人民幣折合港元；{FN.PXUSDHKD['date']} 收盤交叉）", "港元/人民幣", 1.15, sg("fxh")[1], 1.20, "Derived", sg("fxh")[4] + "；" + sg("fxh")[5], "目標價由人民幣換算港元：只影響港元表示。低／高＝約 ±2%（維持前版區間）", "0.0000")
inp("fxu", f"人民幣兌美元（1 美元折合人民幣；{FN.PXUSDCNY['date']} 收盤）", "人民幣/US$", 6.4, sg("fxu")[1], 7.0, "Verified", sg("fxu")[5], "只換算 Tokenomics 美元計價的推論成本；低／高案 6.4／7.0 維持前版區間", "0.0000")
inp("sh_iss", "已發行股份總數（2026-06-30，A 類＋B 類）", "百萬股", None, sg("sh_issued")[1], None, "Verified", sg("sh_issued")[5], "2026 中期報告（法定申報）；3Q26 季報未列期末股數", "#,##0.000")
inp("bb_q3", "2026Q3 回購股數（B 類）", "百萬股", None, sg("bb_q3")[1], None, "Verified", sg("bb_q3")[5], "3Q26 業績公告原文：公司已註銷全部回購股份、未持有庫藏股（cancelled all the Shares Repurchased and did not hold any treasury shares），故全數扣除", "#,##0.000")
inp("dil", "稀釋係數（未歸屬 RSU ÷ 流通股；購股權全數價外）", "%", 0.0188, 0.03165, 0.038, "Derived", "快手 2026-09-30 證券變動月報表（第 2、7、8 頁）：未歸屬 RSU 136.101 百萬股 ÷ 流通股 4,300.230；購股權加權履約價 25.13、45.94、69.82 港元，都高於現價，不稀釋；低＝前九個月會計攤薄 1.88%、高＝11 月底 143.317 加緩衝", "會計攤薄會扣掉還沒認列的服務成本，低估期末實際股數，所以改用未歸屬 RSU 全數", "0.00%")
inp("sh_out", "流通股數（2026-09-30）", "百萬股", None, 4300.229598, None, "Verified", "快手 2026-09-30 證券變動月報表（第 2、7、8 頁）：已發行 4,304,151,598 − 待註銷回購 3,922,000；與 9 月 30 日資產負債表同日", "前版以 6 月底減第 3 季回購推算，漏計第 3 季增發；12 月 18 日為 4,258.183，期間回購用的現金同樣沒有扣，兩邊口徑一致", "#,##0.000")
inp("sh_val", "評價日完全稀釋股數", "百萬股", None, "=@sh_out@*(1+@dil@)", None, "Derived", "流通股 x（1＋稀釋係數）", "", "#,##0.000")
inp("cash_c", "現金及約當現金（2026-09-30）", "百萬人民幣", None, sg("cash")[1], None, "Verified", sg("cash")[5], "", "#,##0")
inp("dep_st", "短期定期存款", "百萬人民幣", None, sg("dep_s")[1], None, "Verified", sg("dep_s")[5], "", "#,##0")
inp("dep_lt", "長期定期存款", "百萬人民幣", None, sg("dep_l")[1], None, "Verified", sg("dep_l")[5], "", "#,##0")
inp("fv_cur", "以公允價值衡量之金融資產（流動，理財與結構性存款等）", "百萬人民幣", None, sg("fv_c")[1], None, "Verified", sg("fv_c")[5], "", "#,##0")
inp("cash_like", "類現金合計（現金＋定存＋流動金融資產）", "百萬人民幣", None, "=@cash_c@+@dep_st@+@dep_lt@+@fv_cur@", None, "Derived", "上列四項相加", "公司定義之可用資金 127.2 十億人民幣（Interested-party）另含非流動金融資產，見下列", "#,##0")
inp("fv_nc", "以公允價值衡量之金融資產（非流動，含非上市股權投資）", "百萬人民幣", None, sg("fv_nc")[1], None, "Verified", sg("fv_nc")[5], "第三層公允價值為管理層估計", "#,##0")
inp("fv_hc", "非流動金融資產估值係數（相對帳面）", "倍", 0.6, 0.8, 1.0, "Assumed", "帳面為管理層估計之公允價值；非上市投資變現折價無揭露", "低案 0.6、高案＝帳面", "0.00")
inp("debt0", "借款（有息負債；本金）", "百萬人民幣", None, 27341.8, None, "Derived", "2026 年第 3 季財報附註 7：銀行借款與票據改按本金，不含應計利息 104；美元票據 15 億美元 × 現價日匯率、人民幣票據 3,500", "含 2026-01 發行高級票據：US$600M 4.125% 2031、US$900M 4.750% 2036、RMB3.5B 2.450% 2031", "#,##0")
inp("kl_liab", "贖回金融負債（北京可靈外部投資人持分；視為債務類求償權）", "百萬人民幣", None, sg("kl_liab")[1], None, "Verified", sg("kl_liab")[5], "只在 DCF 股權橋扣一次（P/S 主腿為市值口徑，v0.3 起不扣）；2026-10-30 增資 19,802 百萬人民幣的現金與負債同額進出，評價日後不另計；投資人若行使 8% 單利贖回權其求償隨時間增加", "#,##0")
inp("kl_r", "北京可靈贖回權單利年報酬", "%", None, 0.08, None, "Interested-party", sg("kl_val")[5], "來源誘因：交易文件條款經媒體轉述，未回原公告核對", "0%")
inp("nci_v", "非控制權益（帳面，2026-09-30）", "百萬人民幣", None, sg("nci")[1], None, "Verified", sg("nci")[5], "只在 DCF 股權橋扣一次；P/S 主腿為市值口徑，v0.3 起不扣", "#,##0")
inp("lease", "租賃負債（IFRS 16，流動＋非流動）", "百萬人民幣", None, sg("lease")[1], None, "Verified", sg("lease")[5], "使用權資產折舊留在營業成本，故基準不計入淨債務；租賃利息另扣（lease_r）", "#,##0")
inp("lease_r", "租賃負債利率（IFRS 16 租賃利息）", "%", 0.03, 0.04, 0.05, "Assumed", "公司未單列；參考公司 2026-01 發行票據票面 2.45%–4.75%（In 頁 debt0 列）", "使用權資產折舊已在營業成本內，但租賃利息列在財務費用，v0.3 起在預測期與永續價值的 NOPAT 扣除；lease_in＝1 時改列債務、不再扣利息", "0.0%")
inp("dep_sl", "折舊滾動法（1＝直線，每年資本支出自次年起按年限平均攤提；0＝舊版餘額遞減滾動）", "0／1", 0, 1, None, "Derived", "計算方式；PL 頁折舊攤銷", "v0.3 新增：舊式五年後仍有約三分之一沒攤完，與折舊年限不符", "0")
inp("lease_in", "租賃負債是否列入淨債務（0＝否；1＝是）", "旗標", 0, 0, 1, "Assumed", "口徑選擇；高案＝租賃負債列為債務", "", "0")

sec("B. 營收：線上營銷服務（命題模組：用戶日 x 每用戶日營收＝廣告負載 x CTR x CPC）")
inp("dau0", "FY2026 平均日活躍使用者（1Q26–3Q26 平均）", "百萬人", None, f"=Q!M{Qr['dau']}", None, "Derived", "快手 App 平均 DAU（Q 頁）", "", "0.0")
inp("gq", "用戶日年增（FY2027 起，＝DAU 年增）", "%", -0.02, 0.01, 0.03, "Assumed", "DAU 4Q24 401.0 → 3Q26 417.3 百萬（Q 頁），近四季年增約 2%；公司稱每 DAU 使用時長下降", "", "0.0%")
inp("al0", "每用戶日廣告曝光數（FY2026，分解用）", "個", None, 1.0, None, "Assumed", "公司未揭露；僅作四因子分解，CPC 由校準反推（Derived）", "只作分解，校準年營收固定，不進敏感度", "0.00")
inp("ctr0", "廣告點擊率（FY2026，分解用）", "%", None, 0.02, None, "Assumed", "公司未揭露；同上", "", "0.0%")
inp("al_g", "每用戶日廣告曝光數年增", "%", -0.01, 0.0, 0.02, "Assumed", "無證據", "", "0.0%")
inp("ctr_g", "點擊率年增", "%", -0.01, 0.0, 0.02, "Assumed", "無證據", "", "0.0%")
inp("g_q4oms", "線上營銷 Q4 26E 年增（＝3Q26 年增 −11.1% 持平）", "%", YOY3["oms"] - 0.05, f"=Q!K{Qr['oms']}/Q!G{Qr['oms']}-1", YOY3["oms"] + 0.05, "Derived", "公司 3Q26 稱 4Q26 營收與獲利可能持續承壓（Interested-party，無數值）；以 3Q26 年增持平，低／高＝±5 個百分點", "", "0.0%")
inp("cpc_g27", "FY2027 每次點擊價格年增（反推：全年營銷營收持平於 3Q26 水準，即 3Q26 x FY2025 ÷ 3Q25）", "%", HG["oms"] - 0.05, f"=(Q!K{Qr['oms']}*Q!L{Qr['oms']}/Q!G{Qr['oms']})/Q!P{Qr['oms']}-1", HG["oms"] + 0.08, "Derived", "『最新季水準持平』反推：不外推改善也不外推惡化；低／高＝−5／+8 個百分點", "FY2027 營銷營收約為此反推值；用戶日年增與情境 AI 項另計，故略有出入", "0.0%")
inp("cpc_g", "每次點擊價格年增（FY2028 起）", "%", -0.02, 0.02, 0.05, "Assumed", "無證據；歷史 CPC 無揭露", "", "0.0%")
inp("s26", "FY2026 由 AI（AIGC 素材與智能投放）帶動的營銷消耗占營銷營收比", "%", 0.10, 0.169, 0.30, "Assumed", "公司稱 4Q25 AIGC 驅動營銷支出約 40 億人民幣（Interested-party），占 4Q25 營銷營收 16.9%（Derived）；其後各季未揭露", "占比口徑為公司自訂", "0.0%")
inp("sai_A", "情境 A：FY2032 AI 帶動營銷消耗占比", "%", None, 0.50, None, "Assumed", "無證據；A＝AI 投放成為主要買量方式且變現順暢", "", "0%")
inp("sai_B", "情境 B：同上", "%", None, 0.40, None, "Assumed", "同上；基準", "", "0%")
inp("sai_C", "情境 C：同上", "%", None, 0.40, None, "Assumed", "同上；C＝占比相同但單位消耗價值低", "", "0%")
inp("rai_A", "情境 A：AI 帶動消耗的每用戶日營收相對值 R（相對非 AI 帶動）", "倍", None, 1.10, None, "Assumed", "無證據；R＞1＝AI 素材與投放使廣告主單位曝光出價更高（增量）", "公司稱 AIGC 帶動消耗但未給無 AI 對照，R 不可由揭露反推", "0.00")
inp("rai_B", "情境 B：同上", "倍", None, 1.03, None, "Assumed", "同上；基準近於 1：AI 消耗多為從既有預算轉入", "", "0.00")
inp("rai_C", "情境 C：同上", "倍", None, 0.90, None, "Assumed", "同上；C＝AI 降低創意成本、單位消耗價格被壓低（侵蝕）", "", "0.00")
inp("lam_A", "情境 A：FY2032 被其他 AI／內容入口分流的用戶日占比", "%", None, 0.0, None, "Assumed", "無證據；DAU 近兩年未下降", "", "0%")
inp("lam_B", "情境 B：同上", "%", None, 0.03, None, "Assumed", "同上", "", "0%")
inp("lam_C", "情境 C：同上", "%", None, 0.08, None, "Assumed", "同上；公司稱每 DAU 時長較去年下降", "", "0%")

sec("C. 營收：直播與其他服務（不含可靈 AI），以及可靈 AI 增量項")
inp("g_q4ls", "直播 Q4 26E 年增（＝3Q26 年增 −19.0% 持平）", "%", YOY3["ls"] - 0.05, f"=Q!K{Qr['ls']}/Q!G{Qr['ls']}-1", YOY3["ls"] + 0.05, "Derived", "直播 1Q26 −13.5%、2Q26 −13.5%、3Q26 −19.0%（Q 頁）", "", "0.0%")
inp("ls27_g", "FY2027 直播年增（反推：全年持平於 3Q26 水準）", "%", HG["ls"] - 0.05, f"=(Q!K{Qr['ls']}*Q!L{Qr['ls']}/Q!G{Qr['ls']})/Q!P{Qr['ls']}-1", HG["ls"] + 0.08, "Derived", "同營銷：最新季水準持平反推", "", "0.0%")
inp("ls28", "直播年增：FY2028", "%", -0.15, -0.05, 0.03, "Assumed", "無證據；單季年增降幅擴大中", "", "0.0%")
inp("ls32", "直播年增：FY2032（FY2028 起線性）", "%", -0.08, 0.0, 0.04, "Assumed", "無證據", "", "0.0%")
inp("g_q4os", "其他服務（不含可靈）Q4 26E 年增（＝3Q26 年增持平）", "%", YOY3["osc"] - 0.05, f"=(Q!K{Qr['os_core']})/Q!G{Qr['os_core']}-1", YOY3["osc"] + 0.05, "Derived", "不含可靈＝其他服務 − 可靈 AI；可靈 3Q26 單季未揭露，以 Assumed 補（k_q3），故此年增含該假設", "", "0.0%")
inp("osc27_g", "FY2027 其他服務（不含可靈）年增（反推：全年持平於 3Q26 水準）", "%", HG["osc"] - 0.05, f"=(Q!K{Qr['os_core']}*Q!L{Qr['os_core']}/Q!G{Qr['os_core']})/Q!P{Qr['os_core']}-1", HG["osc"] + 0.08, "Derived", "同營銷", "", "0.0%")
inp("osc28", "其他服務（不含可靈）年增：FY2028", "%", -0.02, 0.04, 0.08, "Assumed", "無證據；電商 GMV FY2025 +15.0%，2026 年起公司未再揭露金額", "", "0.0%")
inp("osc32", "其他服務（不含可靈）年增：FY2032（FY2028 起線性）", "%", 0.0, 0.05, 0.09, "Assumed", "無證據", "", "0.0%")
inp("k_q3", "可靈 AI 3Q26 單季營收（公司未揭露，Assumed 補）", "百萬人民幣", 600, K_Q3_BASE, 1100, "Assumed", "公司揭露 1Q26 逾 650、2Q26 逾 850（Interested-party）；3Q26 只稱貢獻其他服務成長，未給數；基準取持平於 2Q26", "未找到，不估計為事實：僅為補缺", "#,##0")
inp("k_q4g", "可靈 AI Q4 26E 相對 3Q26 季增", "%", 0.0, 0.10, 0.25, "Assumed", "1Q26→2Q26 季增逾 31%；其後未揭露", "", "0%")
inp("k_fy25", "可靈 AI FY2025 營收（備考）", "百萬人民幣", None, sg("kl_fy25")[1], None, "Interested-party", sg("kl_fy25")[5], "來源誘因：交易文件備考數，媒體轉述；未回原公告核對", "#,##0")
inp("kg27_A", "情境 A：可靈 FY2027 營收年增", "%", None, 0.80, None, "Assumed", "無證據；1H26 年增接近 250%（Interested-party），A＝2027 年增逾 80%", "", "0%")
inp("kg27_B", "情境 B：同上", "%", None, 0.50, None, "Assumed", "同上；基準", "", "0%")
inp("kg27_C", "情境 C：同上", "%", None, 0.20, None, "Assumed", "同上；C＝成長快速放緩", "", "0%")
inp("kg32_A", "情境 A：可靈 FY2032 營收年增（FY2027 至 FY2032 線性）", "%", None, 0.12, None, "Assumed", "無證據", "", "0%")
inp("kg32_B", "情境 B：同上", "%", None, 0.08, None, "Assumed", "同上", "", "0%")
inp("kg32_C", "情境 C：同上", "%", None, 0.0, None, "Assumed", "同上", "", "0%")
inp("kinf_A", "情境 A：可靈推論成本占其營收比", "%", None, 0.40, None, "Assumed", "影片生成每秒算力成本 Tokenomics v22.6 無名稱（待 AI供應鏈 登錄），無法由 Tokenomics 計算；公司未揭露 GPU 成本與毛利", "上緣參照見情境 C 列", "0%")
inp("kinf_B", "情境 B：同上", "%", None, 0.70, None, "Assumed", "同上；基準", "", "0%")
inp("kinf_C", "情境 C：同上", "%", None, 1.00, None, "Assumed", "同上；C＝推論成本吃掉全部營收", "上緣參照（不由此反推比率）：研究包記北京可靈 FY2025 備考營收約 1,100、淨損失約 1,900 百萬人民幣（Interested-party；港交所 2026-07-02 須予披露交易公告）；淨損失約為備考營收 1.7 倍，含研發與營運等全部費用，非單純推論成本，故只當 40%–100% 區間上緣（100%）的旁證，不是該比率的量測值", "0%")
inp("kinf_k", "可靈推論成本比乘數（三情境同乘）", "倍", 0.6, 0.7, 1.0, "Analogy", "類比騰訊個股模型：推論成本約三成是自有 GPU 折舊（software_ai/tencent）", "v0.3 由 1.0 改為 0.7：自有 GPU 已在資本支出與折舊扣過，推論成本再全額扣會重複。可靈算力自有與租用比例未揭露，高案 1.0＝全部租用、沒有重複", "0.00")
inp("kvar", "可靈其他變動成本占其營收比（分成、頻寬、客服）", "%", 0.05, 0.15, 0.30, "Assumed", "無揭露", "", "0%")

sec("D. 廣告端推論成本（讀 Tokenomics 快照；不自行估 token 價格；可靈影片生成不在 Tokenomics 範圍）")
inp("calls", "每個 AI 帶動用戶日的模型呼叫數", "次", 0.1, 0.3, 1.0, "Assumed", "公司未揭露智能投放與素材生成的呼叫量（未找到）", "用戶日 x 占比 x 呼叫數 x token x 單價", "0.00")
inp("tok_base", "每次呼叫 token 數（一般聊天總 token＝新鮮輸入＋快取輸入＋decode）", "token", None, tk_tok, None, "Analogy", f"Tokenomics {TKV} IF_TaskTokFresh／IF_TaskTokCached／IF_TaskTokDec 第 1 項（{SNAPSRC}）", "G2 第 1 條不適用：快手未揭露 token 量；類比聊天基數", "#,##0")
inp("tok_mult", "任務倍數（IF_TaskTokMult 第 1／2 項）", "倍", 1.0, 1.0, tk_mult2, "Analogy", f"Tokenomics {TKV} IF_TaskTokMult 第 2 項 {tk_mult2:.2f}", "對應哪個任務類別待 AI供應鏈 確認", "0.00")
inp("p1", "token 單價級距 1：全成本（IF_FullCostDefault_Luna，GB300 基準）", "US$/M", None, tk_p1, None, "Analogy", f"Tokenomics {TKV}；Luna 級（輕量模型）對應快手自用模型為類比，待 AI供應鏈 登錄", "自營全成本口徑，非市場價", "0.0000")
inp("p2", "token 單價級距 2：全成本（IF_FullCostDefault_Terra，GB300 基準）", "US$/M", None, tk_p2, None, "Analogy", f"Tokenomics {TKV}；同上", "", "0.0000")
inp("p3", "token 單價級距 3：市場價（IF_Price*_Terra 依聊天 token 結構加權）", "US$/M", None, tk_p3, None, "Analogy", f"Tokenomics {TKV} IF_PriceFresh／IF_PriceCached／IF_PriceOut_Terra（OpenAI 有效價）依 IF_TaskTok 結構加權＝({TKI['IF_PriceFresh_Terra']['values']}x{_tf}+{TKI['IF_PriceCached_Terra']['values']}x{_tc}+{TKI['IF_PriceOut_Terra']['values']}x{_td})÷{tk_tok}", "對外購買時的價格；上界", "0.0000")
inp("ptok_idx", "採用的單價級距（1／2／3）", "級", 1, 2, 3, "Analogy", "選擇哪一層 token 價格屬類比（G2 第 1 條）", "高案（3）為只動成本一邊的上界，不含聯動", "0")
inp("r_link", "價格與成本聯動：單價級距每高於 2 一級，R 上調量", "倍", 0.0, 0.0, 0.08, "Assumed", "高價模型品質較佳換得較高變現（G2 第 2 條聯動案）；無證據", "只與單價級距 3 同時改才有效果，見 Sens 聯動案", "0.00")
inp("route", "模型組合：改走低價模型（級距 1）的呼叫比例", "%", 0.0, 0.0, 0.5, "Assumed", "路由到便宜模型（G2 第 2 條模型組合案）", "", "0%")
inp("route_pen", "路由到低價模型的品質代價：R 下修量（全數改走時）", "倍", 0.05, 0.10, 0.20, "Assumed", "無證據", "只與路由比例同時改才有效果，見 Sens 組合案", "0.00")

sec("E. 損益與現金流（稅率與成本率持平於最近四季、EBITDA 利益率取 2026 年前三季；收斂只放敏感度）")
inp("m_ebitda", "EBITDA 利益率（不含其他利得、不含使用權資產折舊加回；FY2027 起；2026 年前三季）", "%", 0.05, f"=Q!M{Qr['ebitda_x']}/Q!M{Qr['rev']}", M_TTM, "Derived", "（營業利益 − 其他利得淨額 ＋ 不動產設備折舊 ＋ 攤銷）÷ 營收，2026 年 1–9 月（Q 頁；3Q26 業績公告 https://macaubusiness.com/kuaishou-technology-announces-third-quarter-2026-unaudited-financial-results/ ）", "v0.3 由近四季 11.8% 改為前三季 9.8%：近四季含 2025 年第四季的高利益率，3Q26 單季已降到 3.3%，公司又說第四季營收與獲利可能持續承壓。低案 5%＝只回到 3Q26 與前三季之間偏低處；高案＝近四季", "0.0%")
inp("m_q4", "Q4 26E EBITDA 利益率（＝3Q26 單季持平）", "%", -0.01, f"=Q!K{Qr['ebitda_x']}/Q!K{Qr['rev']}", M_9M, "Derived", "3Q26 單季（Q 頁）；公司稱第四季營收與獲利可能持續承壓（電話會議 https://quartr.com/events/kuaishou-technology-1024-q3-2026_F9rL5WrR ）", "v0.3 由近四季 11.8% 改為單季 3.3%：舊值等於假設第四季由虧轉盈，和公司說法相反。高案＝前三季平均", "0.0%")
inp("m_inc", "AI 增量營收的流入 EBITDA 比（邊際）", "%", 0.50, 0.75, 0.90, "Assumed", "廣告增量邊際利益高；無揭露", "", "0%")
inp("m_lost", "AI 侵蝕（損失營收）的流出 EBITDA 比（邊際）", "%", 0.70, 0.85, 0.95, "Assumed", "損失的廣告收入固定成本不減；無揭露", "", "0%")
inp("cogs_pct", "營業成本率（近四季）", "%", COGS_PCT - 0.03, f"=Q!N{Qr['cogs']}/Q!N{Qr['rev']}", COGS_PCT + 0.03, "Derived", "營業成本 ÷ 營收，近四季（Q 頁）", "只影響毛利與營業費用的拆分，不影響營業利益（營業利益由 EBITDA 利益率決定）", "0.0%")
inp("og_y", "其他利得淨額占金融資產（類現金＋非流動金融資產帳面）比", "%", 0.0, OG_Y, 0.035, "Derived", "近四季其他利得淨額 2,285 ÷ 金融資產 128,977（Q 頁、本頁）", "其他利得含公允價值變動、匯兌與補助，不含在 EBITDA 與 DCF 的營業現金流；金融資產已於股權橋另計", "0.00%")
inp("fin_net", "淨財務收益與權益法損益（年，近四季）", "百萬人民幣", FIN_NET * 1.5, FIN_NET, 0.0, "Derived", "財務收益（費用）淨額與權益法損益近四季合計（Q 頁）", "含借款利息與贖回負債應計；低案＝1.5 倍負擔", "#,##0")
inp("tax", "稅率（近四季有效稅率）", "%", 0.09, f"=Q!N{Qr['tax']}/Q!N{Qr['pbt']}", 0.15, "Derived", "近四季所得稅 ÷ 稅前利益（Q 頁）；FY2024 僅 1.0%、FY2025 9.0%，逐年上升", "", "0.0%")
inp("da_g_q4", "Q4 26E 折舊攤銷（不含使用權資產）相對 3Q26 季增", "%", 0.0, 0.05, 0.12, "Assumed", "3Q26 1,961、2Q26 1,761、1Q26 1,380（Q 頁）；資本支出高峰後折舊續升", "", "0%")
inp("capex_q1", "資本支出 1Q26", "百萬人民幣", None, sg("capex_q1")[1], None, "Verified", sg("capex_q1")[5], "公司揭露", "#,##0")
inp("capex_q2", "資本支出 2Q26", "百萬人民幣", None, sg("capex_q2")[1], None, "Verified", sg("capex_q2")[5], "公司揭露（約數）", "#,##0")
inp("capex_q3", "資本支出 3Q26", "百萬人民幣", None, sg("capex_q3")[1], None, "Verified", sg("capex_q3")[5], "2026-11-30 依獨立核對補入（原版誤寫未揭露）；3Q26 單季 2,900 遠低於 1Q26 12,100 與 2Q26 5,900", "#,##0")
inp("capex_q4", "資本支出 Q4 26E（DCF stub 用；FY2026E 資本支出＝1Q26＋2Q26＋3Q26 實績＋本列）", "百萬人民幣", 4000, 6000, 9000, "Assumed", "Q4 26E 為本模型假設：公司未給 Q4 指引；基準 6,000 沿用 v0.1 設定（3Q26 實績 2,900 已低於此值，低案 4,000 涵蓋 3Q26 水準略升）；高案 9,000", "", "#,##0")
inp("capex26", "資本支出 FY2026E（＝1Q26＋2Q26＋3Q26 實績＋Q4 26E 假設；公式）", "百萬人民幣", None, "=@capex_q1@+@capex_q2@+@capex_q3@+@capex_q4@", None, "Derived", "9M26 實績 20,900（Verified）＋Q4 26E 假設（Assumed）；區間由 capex_q4 的低／高案帶動", "FY2027 折舊攤銷由 FY2026 資本支出滾動，故 capex_q4 的敏感度同時含 FY2026 資本支出對 FY2027 起折舊的影響", "#,##0")
inp("capex_pct", "資本支出占營收（FY2027 起，持平）", "%", 0.09, 0.13, 0.20, "Assumed", "FY2025 14.9 十億（占營收 10.4%）；FY2026E 約 20%；公司稱 AI 基礎設施投入加大", "資本支出口徑排除使用權資產（租賃留在營業成本）", "0.0%")
inp("capex25", "資本支出 FY2025", "百萬人民幣", None, sg("capex25")[1], None, "Verified", sg("capex25")[5], "", "#,##0")
inp("life", "折舊年限（伺服器與 GPU）", "年", 4, 5, 7, "Assumed", "公司未揭露年限（未找到）；D&A 隨前期資本支出滾動", "", "0")
inp("wc_k", "營運資金增加占營收增量", "%", 0.03, 0.0, -0.05, "Assumed", "歷史比率未計算；平台業務通常為負營運資金", "", "0%")
inp("dps0", "每股股利（FY2025 期末股息，港元；特別股息不計）", "港元", None, sg("dps_final")[1], None, "Verified", sg("dps_final")[5], "特別股息每股 0.46 港元（2025-10 發放）是否經常性公司未說明，不計", "0.00")
inp("dps_g", "每股股利年增", "%", 0.0, 0.0, 0.10, "Assumed", "無揭露政策；公司稱持續股東回報", "", "0%")
inp("sbc_pct", "股票薪酬占營收（近四季；DCF 加回對照用，不進主模型）", "%", None, SBC_PCT, None, "Derived", "近四季股票薪酬 ÷ 營收（Q 頁）", "主模型已把股票薪酬計為費用；Recon 並列加回讀數（G4 第 2 條）", "0.00%")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（中國 10 年期國債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）：取現價日同日；Trading Economics 非官方收盤、單一來源；現金流為人民幣，故用 CN（G11 第 5 條）", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）；與現價日同日")
inp("beta", "β（StockAnalysis 1.27，Blume 調整）", "倍", 0.9, "=0.67*1.27+0.33", 1.6, "Derived", sg("beta_ss")[5] + "（2026-10-15 頁面；第二來源未取得）", "", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.01, 0.025, 0.04, "Assumed", "2026-01 發行 US$ 高級票據 4.125% 2031 減 CN 無風險利率＝約 2.5%（發行當時；票息為揭露、利差為 Derived，未逐檔查證殖利率；本版 rf 換價不重設此利差）", "", "0.0%")
inp("g_tv", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格預設 3%", "", "0.0%")
inp("rel_adj", "同業倍數相對調整：相對倍數（本公司 ÷ 同業；歷史 PS 讀數）", "倍", RMG["sens"]["ps_low"], RMG["ps_reading"], RMG["sens"]["ps_high"], "Derived", "software_ai/data/relmult_hist/out/kuaishou.json：ps_reading（近 20 季相對 P/S 中位）；規格 docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 4 條", "v0.3 停用成長調整後（PSG）讀數：模型 FY2027 營收年減約 5%，3Q26 單季年減 11%，成長為負時該讀數沒有意義。低／高＝近 20 季相對 P/S 最低／最高；兩讀數幾何平均的舊做法列在 Sens", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（高案：資料庫最近一季中位）", "倍", None, _pb, _dbm, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；高案改取歷史資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限（0＝不設下限，燒錢從股權扣；1＝舊版做法，加權用每股價值以 MAX(0, EV) 計）", "0／1", None, 0, 1, "Assumed", "2026-12-24 稽核改定：燒掉的現金要從股權扣；下限改放在股權價值（不低於 0）", "只影響 EV 小於 0 的情境（目前情境 B、C）；股權價值下限 0 固定生效", "0")
inp("comp_nci", "同業比較是否扣非控制權益與可靈贖回負債（0＝不扣；1＝舊版做法）", "0／1", None, 0, 1, "Derived", "市值 ÷ 營收得到的已是母公司股東的市值，同業市值本來就不含少數股權", "v0.3 新增；DCF 股權橋照常扣除", "0")
inp("kl_usd", "北京可靈 2026 年增資投前估值", "百萬美元", None, sg("kl_val")[1], None, "Interested-party", sg("kl_val")[5], "談判價，且投資人附 8% 單利贖回保護，高於普通股公允價值；只作 Recon 對照，不進目標價", "#,##0")
inp("kl_hc", "可靈增資估值折數（對照用）", "倍", 0.3, 0.5, 1.0, "Assumed", "贖回保護與變現折價沒有揭露", "只作 Recon 對照，不進目標價", "0.00")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cons_tp", "市場共識平均目標價（2026-12-04，港元）", "港元", None, sg("cons_tp")[1], None, "Interested-party", sg("cons_tp")[5], "來源誘因：賣方預估；31 家、範圍 10–61.24 港元，只作對照，不進模型", "0.00")

NAMES_SCN = {"sai_A", "sai_B", "sai_C", "rai_A", "rai_B", "rai_C", "lam_A", "lam_B", "lam_C", "tpw_A", "tpw_B", "tpw_C", "kg27_A", "kg27_B", "kg27_C", "kg32_A", "kg32_B", "kg32_C", "kinf_A", "kinf_B", "kinf_C"}
SENS_SKIP = {"r_link", "route_pen"}
SENS_NOMODEL = {"sbc_pct", "kl_hc", "cons_tp"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_kuaishou.py（寫出 data/facts_kuaishou.csv）、research_kuaishou.md；推論成本只讀 data/tokenomics_snapshot_v22.6.json（Tokenomics v22.6）。金額百萬人民幣，每股值先以人民幣算、再轉港元；曆年制，FY2026＝2026-01～2026-12。", None)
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
for k, lab, unit, kA, kB, kC, fm in (("scn_sai", "FY2032 AI 帶動營銷消耗占比", "%", "sai_A", "sai_B", "sai_C", "0%"),
                                      ("scn_rai", "AI 帶動消耗的每用戶日營收相對值 R", "倍", "rai_A", "rai_B", "rai_C", "0.00"),
                                      ("scn_lam", "FY2032 被分流用戶日占比", "%", "lam_A", "lam_B", "lam_C", "0%"),
                                      ("scn_kg27", "可靈 FY2027 營收年增", "%", "kg27_A", "kg27_B", "kg27_C", "0%"),
                                      ("scn_kg32", "可靈 FY2032 營收年增", "%", "kg32_A", "kg32_B", "kg32_C", "0%"),
                                      ("scn_kinf", "可靈推論成本占其營收比", "%", "kinf_A", "kinf_B", "kinf_C", "0%"),
                                      ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k)
    put(IN, f"B{r}", lab)
    put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在 AI 驅動（AI 帶動占比、R、分流、可靈成長與推論成本）分化（見 README『情境分化依據』）")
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
put(Q, "A1", "Q — 歷史事實（快手業績公告與新聞稿；逐列來源。百萬人民幣；DAU 百萬）", BOLD)
put(Q, "A2", "L＝FY2025（1Q25–4Q25 加總）、M＝9M26 實績、N＝近四季（4Q25–3Q26）、O＝Q4 26E（In 頁成長率與 3Q26 單季利益率）、P＝FY2026E（M＋O）。可靈 AI 營收：公司只揭露下限或單季值，3Q26 未揭露（In 頁 Assumed 補）。全文逐列見 data/facts_kuaishou.csv。", None)
QH = ["鍵", "指標", "單位"] + FN.QS + ["FY2025", "9M26A", "近四季", "Q4 26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}   # D..K
cD, cE, cF, cG, cH, cI, cJ, cK = (L(4 + i) for i in range(8))
FLOWQ = ["rev", "oms", "ls", "os", "kling", "os_core", "cogs", "oi", "ogain", "ebit_x", "dep", "amort", "da", "ebitda_x", "fin", "eqm", "pbt", "tax", "ni", "sbc"]
DERIVQ = {"os_core": "={c}{os}-{c}{kling}", "ebit_x": "={c}{oi}-{c}{ogain}", "da": "={c}{dep}+{c}{amort}", "ebitda_x": "={c}{ebit_x}+{c}{da}"}
QLAB2 = {"os_core": "其他服務（不含可靈 AI；模型分類，Derived）", "ebit_x": "營業利益（不含其他利得淨額；Derived）", "da": "折舊攤銷（不動產設備折舊＋無形資產攤銷；不含使用權資產折舊，Derived）",
         "ebitda_x": "EBITDA（不含其他利得、不加回使用權資產折舊；Derived）", "kling": "可靈 AI 營收（公司揭露下限「逾」或單季值；3Q26 為 In 頁 Assumed）"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k)
    put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k))
    put(Q, f"C{rr}", FN.QUNIT.get(k, "百萬人民幣"))
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            if v is not None:
                put(Q, f"{QC[q]}{rr}", v, BLUE, None, "0.0")
    if k in DERIVQ:
        for q in FN.QS:
            c = QC[q]
            if k == "os_core" and q in ("4Q24", "1Q25", "2Q25"): continue
            put(Q, f"{c}{rr}", DERIVQ[k].format(c=c, **QROW), None, None, "0.0")
    if k in FLOWQ:
        put(Q, f"L{rr}", f"=SUM({cE}{rr}:{cH}{rr})", None, None, "0.0")
        put(Q, f"M{rr}", f"=SUM({cI}{rr}:{cK}{rr})", None, None, "0.0")
        put(Q, f"N{rr}", f"=SUM({cH}{rr}:{cK}{rr})", None, None, "0.0")
        put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "0.0")
    tag = "Derived" if k in DERIVQ else ("Interested-party" if k == "kling" else "Verified")
    put(Q, f"Q{rr}", tag)
    put(Q, f"R{rr}", "由上列 Derived" if tag == "Derived" else FN.SRC_Q["3Q26"] + "（各季取該季公告或次年比較欄）")
    if k == "kling": put(Q, f"S{rr}", "管理層自揭 KPI；下限；3Q26 未揭露")
R_ = QROW
# 可靈：K 欄（3Q26）與 FY2025 備考
put(Q, f"{cK}{R_['kling']}", f"={I('k_q3')}", None, None, "0.0")
put(Q, f"L{R_['kling']}", f"={I('k_fy25')}", None, None, "0.0")
put(Q, f"L{R_['os_core']}", f"=L{R_['os']}-L{R_['kling']}", None, None, "0.0")
put(Q, f"M{R_['kling']}", f"=SUM({cI}{R_['kling']}:{cK}{R_['kling']})", None, None, "0.0")
put(Q, f"N{R_['kling']}", f"=SUM({cH}{R_['kling']}:{cK}{R_['kling']})", None, None, "0.0")
for k in ("dau",):
    rr = QROW[k]
    put(Q, f"L{rr}", f"=AVERAGE({cE}{rr}:{cH}{rr})", None, None, "0.0")
    put(Q, f"M{rr}", f"=AVERAGE({cI}{rr}:{cK}{rr})", None, None, "0.0")
    put(Q, f"N{rr}", f"=AVERAGE({cH}{rr}:{cK}{rr})", None, None, "0.0")
# Q4E（O 欄）
O_ = lambda k: f"O{R_[k]}"
put(Q, O_("oms"), f"={cH}{R_['oms']}*(1+{I('g_q4oms')})", None, None, "0.0")
put(Q, O_("ls"), f"={cH}{R_['ls']}*(1+{I('g_q4ls')})", None, None, "0.0")
put(Q, O_("os_core"), f"={cH}{R_['os_core']}*(1+{I('g_q4os')})", None, None, "0.0")
put(Q, O_("kling"), f"={cK}{R_['kling']}*(1+{I('k_q4g')})", None, None, "0.0")
put(Q, O_("os"), f"={O_('os_core')}+{O_('kling')}", None, None, "0.0")
put(Q, O_("rev"), f"={O_('oms')}+{O_('ls')}+{O_('os')}", None, None, "0.0")
put(Q, O_("da"), f"={cK}{R_['da']}*(1+{I('da_g_q4')})", None, None, "0.0")
put(Q, O_("ebitda_x"), f"={I('m_q4')}*{O_('rev')}", None, None, "0.0")
put(Q, O_("ebit_x"), f"={O_('ebitda_x')}-{O_('da')}", None, None, "0.0")
put(Q, O_("ogain"), f"={I('og_y')}*({I('cash_like')}+{I('fv_nc')})/4", None, None, "0.0")
put(Q, O_("oi"), f"={O_('ebit_x')}+{O_('ogain')}", None, None, "0.0")
put(Q, O_("cogs"), f"={I('cogs_pct')}*{O_('rev')}", None, None, "0.0")
put(Q, O_("fin"), f"={I('fin_net')}/4", None, None, "0.0")
put(Q, O_("pbt"), f"={O_('oi')}+{O_('fin')}", None, None, "0.0")
put(Q, O_("tax"), f"={O_('pbt')}*{I('tax')}", None, None, "0.0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "0.0")
for k in ("dep", "amort", "eqm", "sbc"):
    Q[f"O{R_[k]}"].value = None; Q[f"P{R_[k]}"].value = None
put(Q, f"P{R_['fin']}", f"=M{R_['fin']}+M{R_['eqm']}+O{R_['fin']}", None, None, "0.0")
put(Q, f"P{R_['dau']}", None)
QSR = QROW["dau"] + 3
put(Q, f"A{QSR}", "單點事實（facts_kuaishou.py 的 SINGLE；數值＝D 欄）", BOLD)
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
# Hist 頁：年度歷史（FY2021–FY2025）
# =====================================================================================
HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2021–FY2025；百萬人民幣）。FY2021–FY2022 的分類營收與營業利益未取得（留空），FY2023–FY2025 取公司業績公告", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    for j, v in enumerate(vals):
        if v is not None: put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0")
    put(HS, f"H{rr}", "Verified"); put(HS, f"I{rr}", "快手 4Q25／4Q24 業績公告、2025 年報五年摘要；FY2021 淨損失含可轉換可贖回優先股公允價值變動（上市前後會計影響）")
    rr += 1
put(HS, f"A{rr}", "檢查：分類營收合計 − 合併營收（FY2023–FY2025）")
for j in (2, 3, 4):
    c = L(3 + j)
    put(HS, f"{c}{rr}", f"={c}{HR_['y_oms']}+{c}{HR_['y_ls']}+{c}{HR_['y_os']}-{c}{HR_['y_rev']}", None, None, "0.0")
rr += 1
for k, (lab, d) in FN.YOPX.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    for y, v in d.items():
        put(HS, f"{L(3+FN.YYR.index(y))}{rr}", v, BLUE, None, "#,##0")
    put(HS, f"H{rr}", "Verified"); put(HS, f"I{rr}", "快手 4Q25 業績公告（FY2024、FY2025）")
    rr += 1
HS.column_dimensions["A"].width = 52

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分類推導與損益（百萬人民幣；三情境 A／B／C；FY2023A–FY2025A 實績，FY2026E＝9M26 實績＋Q4 預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組（原型 A，按廣告計價）：線上營銷服務＝用戶日 Q x（1 − 分流 λ）x 每用戶日營收 u x（1 + 占比 s x（R − 1）），u＝廣告負載 x 點擊率 x 每次點擊價格（CPC 由 FY2026 校準反推）。AI 淨效果＝增量（Q・s・(R−1)・u）＋ 侵蝕（−λ・Q・u）＋ 可靈 AI 營收 − 廣告端推論成本（Q・s・呼叫數・token・單價・匯率）− 可靈推論成本。損益平衡 R*＝1 + 推論成本 ÷ 單位營收。可靈 AI 為獨立的 AI 增量項（營收 x（1 − 推論成本比 − 其他變動成本比）進 EBITDA），推論成本比為 Assumed（影片生成不在 Tokenomics 範圍，待 AI供應鏈 登錄）。營業利益由 EBITDA 利益率減折舊攤銷得出，其他利得淨額與淨財務損益列營業外（現金與金融資產已在股權橋）。FY2027E 以 3Q26 水準持平反推（不外推改善或惡化）。", None)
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


BLOCK = ["q", "lam", "sh", "reff", "al", "ctr", "cpc", "u", "base", "ero", "inc", "oms", "chk_id", "ls", "osc", "kl", "os", "rev", "chk_seg", "chk_os",
         "inf", "kinf", "ai_net", "rstar", "dinc", "dinf", "dk", "ai_oi", "ebitda", "da", "capex", "ebit", "ogain", "oi", "om", "cogs", "gp", "opx", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {"q": ("用戶日 Q（總，未扣分流；DAU x 365 ÷ 1000）", "十億用戶日"), "lam": ("分流占比 λ（被其他 AI／內容入口分走的用戶日）", "%"), "sh": ("AI 帶動營銷消耗占比 s", "%"),
         "reff": ("AI 帶動消耗的每用戶日營收相對值 R（含聯動與路由）", "倍"), "al": ("每用戶日廣告曝光數（廣告負載）", "個"), "ctr": ("廣告點擊率 CTR", "%"), "cpc": ("每次點擊價格 CPC（校準年由營收反推；隨 u 的每千用戶日口徑）", "人民幣／每千次點擊"),
         "u": ("每用戶日營收 u＝廣告負載 x CTR x CPC（營銷營收百萬人民幣 ÷ 十億用戶日）", "人民幣／每千用戶日"), "base": ("基礎營收 Q・u（無 AI 差異、無侵蝕）", "百萬人民幣"), "ero": ("AI 侵蝕：分流損失 −λ・Q・u", "百萬人民幣"),
         "inc": ("AI 增量：(1−λ)・Q・u・s・(R−1)", "百萬人民幣"), "oms": ("線上營銷服務", "百萬人民幣"), "chk_id": ("檢查：線上營銷服務 − Q(1−λ)u(1+s(R−1))", "百萬人民幣"),
         "ls": ("直播", "百萬人民幣"), "osc": ("其他服務（不含可靈 AI）", "百萬人民幣"), "kl": ("可靈 AI（AI 增量項）", "百萬人民幣"), "os": ("其他服務", "百萬人民幣"), "rev": ("合併營收", "百萬人民幣"),
         "chk_seg": ("檢查：分部合計 − 合併營收", "百萬人民幣"), "chk_os": ("檢查：子線合計 − 分部（其他服務＝不含可靈＋可靈）", "百萬人民幣"),
         "inf": ("廣告端推論成本（讀 Tokenomics 全成本，類比）", "百萬人民幣"), "kinf": ("可靈推論成本（營收 x 推論成本比；Assumed）", "百萬人民幣"),
         "ai_net": ("AI 淨效果（營收層：增量 + 侵蝕 + 可靈營收 − 廣告端推論 − 可靈推論）", "百萬人民幣"), "rstar": ("損益平衡 R*（增量剛好抵廣告端推論成本）", "倍"),
         "dinc": ("AI 增量相對 FY2026 校準年", "百萬人民幣"), "dinf": ("廣告端推論成本相對 FY2026 校準年", "百萬人民幣"), "dk": ("可靈營收相對 FY2026 校準年", "百萬人民幣"),
         "ai_oi": ("AI 淨效果（EBITDA 層，相對 FY2026：增量 x 邊際 + 侵蝕 x 邊際 + 可靈增量 x (1−成本比) − 廣告端推論）", "百萬人民幣"),
         "ebitda": ("EBITDA（不含其他利得）", "百萬人民幣"), "da": ("折舊攤銷（不動產設備與無形資產；不含使用權資產）", "百萬人民幣"), "capex": ("資本支出", "百萬人民幣"),
         "ebit": ("營業利益（不含其他利得淨額；DCF 用）", "百萬人民幣"), "ogain": ("其他利得淨額", "百萬人民幣"), "oi": ("營業利益（IFRS 口徑，含其他利得淨額）", "百萬人民幣"), "om": ("營業利益率", "%"),
         "cogs": ("營業成本（含推論成本增量）", "百萬人民幣"), "gp": ("毛利", "百萬人民幣"), "opx": ("營業費用（淨，殘差＝毛利 − 營業利益）", "百萬人民幣"), "nonop": ("營業外淨額（財務收益費用與權益法損益）", "百萬人民幣"),
         "pbt": ("稅前利益", "百萬人民幣"), "tax": ("所得稅", "百萬人民幣"), "ni": ("稅後淨利（合計；歸屬母公司拆分只有年度值）", "百萬人民幣"), "eps": ("EPS（合計淨利 ÷ 完全稀釋股數，人民幣；FY2026 含全年淨利）", "人民幣")}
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
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        if j < 3:
            hc = {0: "E", 1: "F", 2: "G"}[j]
            f["rev"] = f"=Hist!{hc}{HR_['y_rev']}"
            if True:
                if j == 0:
                    f["oms"] = f"=Hist!E{HR_['y_oms']}"; f["ls"] = f"=Hist!E{HR_['y_ls']}"; f["os"] = f"=Hist!E{HR_['y_os']}"
                    f["cogs"] = f"=Hist!E{HR_['y_rev']}-Hist!E{HR_['y_gp']}"; f["oi"] = f"=Hist!E{HR_['y_oi']}"; f["ogain"] = f"=Hist!E{HR_['y_ogain']}"
                    f["nonop"] = f"=Hist!E{HR_['y_fin']}+Hist!E{HR_['y_eqm']}"; f["tax"] = f"=Hist!E{HR_['y_tax']}"
                elif j == 1:
                    f["oms"] = f"=Hist!F{HR_['y_oms']}"; f["ls"] = f"=Hist!F{HR_['y_ls']}"; f["os"] = f"=Hist!F{HR_['y_os']}"
                    f["cogs"] = f"=Hist!F{HR_['y_cogs']}"; f["oi"] = f"=Hist!F{HR_['y_oi']}"; f["ogain"] = f"=Hist!F{HR_['y_ogain']}"
                    f["nonop"] = f"=Hist!F{HR_['y_fin']}+Hist!F{HR_['y_eqm']}"; f["tax"] = f"=Hist!F{HR_['y_tax']}"
                    f["da"] = f"=Hist!F{HR_['y_dep']}+Hist!F{HR_['y_amort']}"
                else:
                    f["oms"] = f"={QLc('oms')}"; f["ls"] = f"={QLc('ls')}"; f["os"] = f"={QLc('os')}"; f["kl"] = f"={QLc('kling')}"; f["osc"] = f"={QLc('os_core')}"
                    f["cogs"] = f"={QLc('cogs')}"; f["oi"] = f"={QLc('oi')}"; f["ogain"] = f"={QLc('ogain')}"
                    f["nonop"] = f"={QLc('fin')}+{QLc('eqm')}"; f["tax"] = f"={QLc('tax')}"; f["da"] = f"={QLc('da')}"; f["capex"] = f"={I('capex25')}"
                    f["chk_os"] = f"={c}{R['osc']}+{c}{R['kl']}-{c}{R['os']}"
                f["chk_seg"] = f"={c}{R['oms']}+{c}{R['ls']}+{c}{R['os']}-{c}{R['rev']}"
                f["ebit"] = f"={c}{R['oi']}-{c}{R['ogain']}"
                if j > 0: f["ebitda"] = f"={c}{R['ebit']}+{c}{R['da']}"
                f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
                f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"; f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        else:
            first = j == 3
            f["q"] = f"={I('dau0')}*365/1000" if first else f"={p}{R['q']}*(1+{I('gq')})"
            f["lam"] = 0 if first else f"={scn(s,'lam')}*{c}${SR_}"
            f["sh"] = f"={I('s26')}+({scn(s,'sai')}-{I('s26')})*{c}${SR_}"
            f["reff"] = f"={scn(s,'rai')}+{I('r_link')}*MAX(0,{pidx}-2)-{I('route_pen')}*{I('route')}"
            if first:
                f["oms"] = f"={QP('oms')}"
                f["u"] = f"={c}{R['oms']}/({c}{R['q']}*(1+{c}{R['sh']}*({c}{R['reff']}-1)))"
                f["al"] = f"={I('al0')}"; f["ctr"] = f"={I('ctr0')}"; f["cpc"] = f"={c}{R['u']}/({c}{R['al']}*{c}{R['ctr']})"
                f["ls"] = f"={QP('ls')}"; f["osc"] = f"={QP('os_core')}"; f["kl"] = f"={QP('kling')}"
                f["dinc"] = 0; f["dinf"] = 0; f["dk"] = 0
                f["capex"] = f"={I('capex26')}"; f["da"] = f"={QP('da')}"
                f["ebitda"] = f"={QP('ebitda_x')}"; f["ogain"] = f"={QP('ogain')}"
                f["cogs"] = f"={QP('cogs')}"; f["nonop"] = f"={QP('fin')}"; f["tax"] = f"={QP('tax')}"
            else:
                cg = I("cpc_g27") if j == 4 else I("cpc_g")
                f["al"] = f"={p}{R['al']}*(1+{I('al_g')})"; f["ctr"] = f"={p}{R['ctr']}*(1+{I('ctr_g')})"
                f["cpc"] = f"={p}{R['cpc']}*(1+{cg})"
                f["u"] = f"={c}{R['al']}*{c}{R['ctr']}*{c}{R['cpc']}"
                f["oms"] = f"={c}{R['base']}+{c}{R['ero']}+{c}{R['inc']}"
                f["ls"] = f"={p}{R['ls']}*(1+{I('ls27_g')})" if j == 4 else f"={p}{R['ls']}*(1+{path('ls28','ls32',c,CR2)})"
                f["osc"] = f"={p}{R['osc']}*(1+{I('osc27_g')})" if j == 4 else f"={p}{R['osc']}*(1+{path('osc28','osc32',c,CR2)})"
                f["kl"] = f"={p}{R['kl']}*(1+{scn(s,'kg27')}+({scn(s,'kg32')}-{scn(s,'kg27')})*{c}${CR})"
                f["dinc"] = f"={c}{R['inc']}-$F{R['inc']}"; f["dinf"] = f"={c}{R['inf']}-$F{R['inf']}"; f["dk"] = f"={c}{R['kl']}-$F{R['kl']}"
                f["capex"] = f"={c}{R['rev']}*{I('capex_pct')}"
                # 折舊（v0.3）：直線法。FY2026E 既有折舊逐年遞減到 0，之後每年資本支出自次年起按年限平均攤提；第一年與舊式相同。
                _k = j - 3
                _sl = f"$F{R['da']}*MAX(0,1-{_k}/{I('life')})" + "".join(f"+{CL[j - _i]}{R['capex']}/{I('life')}*MAX(0,MIN(1,{I('life')}-{_i - 1}))" for _i in range(1, _k + 1))
                f["da"] = f"=IF({I('dep_sl')}=1,{_sl},{p}{R['da']}+({p}{R['capex']}-{p}{R['da']})/{I('life')})"
                f["ebitda"] = (f"={I('m_ebitda')}*({c}{R['rev']}-{c}{R['dinc']}-{c}{R['ero']}-{c}{R['dk']})+{I('m_inc')}*{c}{R['dinc']}+{I('m_lost')}*{c}{R['ero']}"
                               f"+{c}{R['dk']}*(1-{scn(s,'kinf')}*{I('kinf_k')}-{I('kvar')})-{c}{R['dinf']}")
                f["ogain"] = f"={I('og_y')}*({I('cash_like')}+{I('fv_nc')})"
                f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}+{c}{R['dinf']}+{scn(s,'kinf')}*{I('kinf_k')}*{c}{R['dk']}"
                f["nonop"] = f"={I('fin_net')}"
                f["tax"] = f"={c}{R['pbt']}*{I('tax')}"
            f["base"] = f"={c}{R['q']}*{c}{R['u']}"
            f["ero"] = f"=-{c}{R['lam']}*{c}{R['base']}"
            f["inc"] = f"=(1-{c}{R['lam']})*{c}{R['base']}*{c}{R['sh']}*({c}{R['reff']}-1)"
            f["chk_id"] = f"={c}{R['oms']}-{c}{R['q']}*(1-{c}{R['lam']})*{c}{R['u']}*(1+{c}{R['sh']}*({c}{R['reff']}-1))"
            f["os"] = f"={c}{R['osc']}+{c}{R['kl']}"
            f["rev"] = f"={c}{R['oms']}+{c}{R['ls']}+{c}{R['os']}"
            f["chk_seg"] = f"={c}{R['oms']}+{c}{R['ls']}+{c}{R['os']}-{c}{R['rev']}"
            f["chk_os"] = f"={c}{R['osc']}+{c}{R['kl']}-{c}{R['os']}"
            f["inf"] = f"={c}{R['q']}*(1-{c}{R['lam']})*{c}{R['sh']}*{I('calls')}*{tokx}*{peff}*{I('fxu')}/1000"
            f["kinf"] = f"={c}{R['kl']}*{scn(s,'kinf')}*{I('kinf_k')}"
            f["ai_net"] = f"={c}{R['inc']}+{c}{R['ero']}+{c}{R['kl']}-{c}{R['inf']}-{c}{R['kinf']}"
            f["rstar"] = f"=IF({c}{R['sh']}*{c}{R['base']}*(1-{c}{R['lam']})=0,0,1+{c}{R['inf']}/({c}{R['sh']}*{c}{R['base']}*(1-{c}{R['lam']})))"
            f["ai_oi"] = f"={I('m_inc')}*{c}{R['dinc']}+{I('m_lost')}*{c}{R['ero']}+{c}{R['dk']}*(1-{scn(s,'kinf')}*{I('kinf_k')}-{I('kvar')})-{c}{R['dinf']}"
            f["ebit"] = f"={c}{R['ebitda']}-{c}{R['da']}"
            f["oi"] = f"={c}{R['ebit']}+{c}{R['ogain']}"
            f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
            f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"; f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["eps"] = f"={c}{R['ni']}/{I('sh_val')}"
        if j == 3:
            f["rev"] = f"={QP('rev')}"
            f["os"] = f"={QP('os')}"
            f["chk_seg"] = f"={c}{R['oms']}+{c}{R['ls']}+{c}{R['os']}-{c}{R['rev']}"
            f["chk_os"] = f"={c}{R['osc']}+{c}{R['kl']}-{c}{R['os']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.000" if k in ("reff", "rstar", "al") else ("0.00" if k in ("u", "cpc", "eps") else "#,##0.0"))
        if j == 3:
            # FY2026E：EBIT 與 OI 取 Q 頁（9M 實績＋Q4E），與上列單位經濟校準一致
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
           ("opx", "營業費用（淨，含其他利得）", "百萬人民幣", lambda c, j: f"={c}{RB['opx']}"), ("oi", "營業利益", "百萬人民幣", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額）", "百萬人民幣", lambda c, j: f"={c}{RB['nonop']}"), ("pti", "稅前利益", "百萬人民幣", lambda c, j: f"={c}{RB['pbt']}"),
           ("tax", "所得稅", "百萬人民幣", lambda c, j: f"={c}{RB['tax']}"),
           ("ni", "稅後淨利（合計）", "百萬人民幣", lambda c, j: f"={c}{RB['ni']}"), ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（合計淨利 ÷ 完全稀釋股數，人民幣；FY2023A–FY2025A 未取得）", "人民幣", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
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
put(PL, f"A{row}", "標準損益表口徑：IFRS 合併（非 Non-GAAP 調整後）；營業利益含其他利得淨額，與公司揭露一致（預測期其他利得淨額＝金融資產 x 近四季比率）。營業費用為殘差（毛利 − 營業利益）。FY2023A 取自 FY2024 業績公告比較欄（折舊攤銷、資本支出未取得，留空）。FY2026E＝9M26 實績＋Q4 預測。歸屬母公司拆分只有年度值，EPS 以合計淨利計；預測期稅率取近四季有效稅率。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 全部年度；差額＝分部合計 − 合併營收，百萬人民幣）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：AI 恆等式（線上營銷服務）差額（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_id']})" for c in CL[3:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：子線合計 − 分部（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_os']})" for c in CL[2:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股票薪酬已計為費用、不加回）", BOLD)
put(DC, "A2", "金額百萬人民幣。期中折現；FY2026 只計評價日（2026-09-30）之後的 Q4 stub（以 Q 頁 Q4 26E 的 EBIT、折舊與 In 頁 Q4 資本支出直接算，不用全年比例）。折舊攤銷為直線法：每年資本支出自次年起按折舊年限平均攤提，FY2026 既有折舊逐年遞減（PL 頁；v0.3）。NOPAT 另扣租賃利息（v0.3）。EBIT 不含其他利得淨額，金融資產已在股權橋。收支關卡取全年 FCFF。", None)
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
LINT = f"{I('lease')}*{I('lease_r')}*(1-{I('lease_in')})"   # IFRS 16 租賃利息（年）：使用權資產折舊已在 EBIT，利息在財務費用，須從 NOPAT 扣；租賃改列債務時不再扣
row = 9
for s in "ABC":
    put(DC, f"A{row}", f"情境 {s}", BOLD, HDR)
    row += 1
    rows = {}
    for k, lab in (("oi", "營業利益（EBIT；不含其他利得淨額與權益法損益）"), ("nopat", "NOPAT＝（EBIT − 租賃利息）×（1 − 稅率）"), ("da", "＋折舊攤銷"), ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2026 Q4 stub FCFF（（Q4 26E EBIT − 租賃利息）x (1−稅率) ＋ 折舊 − Q4 資本支出）"), ("pv", "FCFF 現值（FY2026 取 stub）"), ("int", "稅後淨利息（只算借款利息 x 稅前負債成本 x (1 − 稅率)；未計類現金利息收入，故偏保守）"),
                   ("div", "股利（每股股利 ÷ 港元兌人民幣 x 流通股數）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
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
        put(DC, f"{c}{rows['nopat']}", f"=({c}{rows['oi']}-{LINT})-MAX(0,{c}{rows['oi']}-{LINT})*{I('tax')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['da']}", f"=PL!{c}{R['da']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['capex']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        if j == 3:
            put(DC, f"{c}{rows['stub']}", f"=(Q!O{QROW['ebit_x']}-{LINT}*{c}$5)*(1-{I('tax')})+Q!O{QROW['da']}-{I('capex_q4')}", None, None, "#,##0.0")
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
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub）；股利＝每股股利（港元）÷ 港元兌人民幣 x 流通股數；贖回負債應計報酬為非現金，不計入。稅後淨利息只算借款利息，未計類現金（約 1,000 億人民幣）的利息收入，收支關卡因此偏保守；利息收入未納入的理由是 FCFF 與股權橋已把類現金當作可分配資產，若加回會與股權橋重複計價。")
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
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.0），評價日 2026-09-30，推到目標時點；人民幣估值以 In 頁港元兌人民幣轉為港元。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），不扣非控制權益與贖回負債、除以流通股數（市值口徑；v0.3）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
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
               ("kdat", "稅後負債成本（借款稅後與贖回負債 8% 依規模加權）"), ("emkt", "股權市值（百萬人民幣，現價 ÷ 港元兌人民幣 x 完全稀釋股數）"), ("dmkt", "借款加贖回負債（百萬人民幣）"), ("we", "股權權重"), ("wacc", "WACC"),
               ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝MAX(0, FY2032 NOPAT x (1 + g))（持續虧損不外推到永續）"), ("tv", "永續價值＝NOPAT(FY2033) x (1 − g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（v0.3 起不設下限，負值照扣；In 頁 ev_floor 改 1 為舊版的 MAX(0, EV)）"), ("ncash", "＋類現金（現金、定存、流動金融資產；2026-09-30）"), ("fvnc", "＋非流動金融資產（帳面 x 估值係數）"), ("debt", "− 借款"), ("kl", "− 北京可靈贖回金融負債（外部投資人求償）"),
               ("lease", "− 租賃負債（僅旗標 lease_in＝1 時）"), ("nci", "− 非控制權益"), ("eqv", "股權價值"), ("shr", "每股價值（人民幣，評價日）"), ("shv", "每股價值（港元，評價日）"), ("shvf", "加權用每股價值（港元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（港元；類現金、金融資產 − 借款 − 贖回負債 − 租賃 − 非控制權益）"), ("dcf12", "DCF 情境價值推到 12 個月後（港元；加權用每股價值 x (1+ke) − 股利）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 股數（G6，與 PS／PSG 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（歷史 PS 讀數）"),
               ("ttm_el", "目標日在 FY2027 內已過比例（TTM＝比例 x FY2027E ＋ (1 − 比例) x FY2026E）"), ("rel", "相對倍數（歷史 PS 讀數，Derived）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["sh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("ttm_t", "目標時點 TTM 營收（百萬人民幣）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（百萬人民幣；市值口徑，不扣非控制權益與贖回負債）"), ("ps_ps", "主腿每股價值（港元，目標時點）＝Comparable 主腿")):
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
               ("rm_geo", "兩讀數幾何平均（對照，v0.3 起不採用；歷史相對倍數資料庫）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x 成長比）"),
               ("rm_g", f"　成長比（本公司 ÷ 同業中位的 TTM 營收年增；取 {RMG['growth_ratio']['quarter']} 季，同業 {RMG['growth_ratio']['n_peers']} 家：{'、'.join(RMG['growth_ratio']['peers_used'])}）"), ("rm_cg", f"　本公司 TTM 營收年增（{RMG['growth_ratio']['quarter']}；人民幣報表幣別口徑）"), ("rm_pg", "　同業中位 TTM 營收年增"), ("rm_div", "　兩讀數差異（相對）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "DCF 與 Comparable 落差分解（情境 B，每股，港元；G2 第 8 條）", BOLD); r += 1
for k, lab in (("gp_gap", "落差＝Comparable − DCF（目標時點；加權用 DCF）"), ("gp_sbc", "其中股票薪酬（加回版 DCF − 標準 DCF；評價日每股；P/S 主腿為股權口徑、不扣股票薪酬）"),
               ("gp_lev", "其中槓桿（P/S 主腿扣非控制權益與贖回負債 − DCF 含非營運淨資產；P/S 主腿不加淨現金；每股）"),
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
VR["ai_net"] = r; put(V, f"A{r}", "AI 淨效果（營收層，增量 + 侵蝕 + 可靈營收 − 推論成本）FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E EBITDA 層：情境 A − 情境 C（百萬人民幣）"); r += 1
VR["kl_B"] = r; put(V, f"A{r}", "可靈 AI 營收 FY2032E：A／B／C（百萬人民幣）"); r += 1
VR["kn_B"] = r; put(V, f"A{r}", "可靈 AI 淨貢獻 FY2032E（營收 − 推論成本 − 其他變動成本）：A／B／C（百萬人民幣）"); r += 1

put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['rf_flag']}", f'=IF(ABS(NETWORKDAYS(MIN({I("rf_date")},{I("px_date")}),MAX({I("rf_date")},{I("px_date")}))-1)>2,"逾期","未逾期（取值日 '+RF['date']+'，現金流人民幣用 CN）")')
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"=B{VR['rf']}+{I('kd_sp')}", None, None, "0.00%")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}+{I('kl_liab')}", None, None, "#,##0")
put(V, f"B{VR['kdat']}", f"=({I('debt0')}*B{VR['kd']}*(1-{I('tax')})+{I('kl_liab')}*{I('kl_r')})/B{VR['dmkt']}", None, None, "0.00%")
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
    put(V, f"{c}{VR['ncash']}", f"={I('cash_like')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['fvnc']}", f"={I('fv_nc')}*{I('fv_hc')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-{I('debt0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl']}", f"=-{I('kl_liab')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['lease']}", f"=-{I('lease')}*{I('lease_in')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['nci']}", f"=-{I('nci_v')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['kl']}+{c}{VR['lease']}+{c}{VR['nci']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shr']}", f"={c}{VR['eqv']}/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['shr']}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['shvf']}", f"=MAX(0,{c}{VR['evf']}+{c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['kl']}+{c}{VR['lease']}+{c}{VR['nci']})/{I('sh_val')}*{I('fxh')}", None, None, "0.00")   # 股東責任有限：股權價值不低於 0；企業價值不設下限（燒錢從股權扣）
    put(V, f"{c}{VR['nonop_ps']}", f"=({c}{VR['ncash']}+{c}{VR['fvnc']}+{c}{VR['debt']}+{c}{VR['kl']}+{c}{VR['lease']}+{c}{VR['nci']})/{I('sh_val')}*{I('fxh')}", None, None, "0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shvf']}*(1+$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{CL[4]}{R['rev']}+(1-$B${VR['ttm_el']})*PL!{CL[3]}{R['rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}-{I('comp_nci')}*({I('nci_v')}+{I('kl_liab')})", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{I('sh_out')}*{I('fxh')}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_oi']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl_B']}", f"=PL!{CL[9]}{R['kl']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kn_B']}", f"=PL!{CL[9]}{R['kl']}-PL!{CL[9]}{R['kinf']}-PL!{CL[9]}{R['kl']}*{I('kvar')}", None, None, "#,##0.0")
put(V, f"B{VR['own_ps']}", f"={I('px')}/{I('fxh')}*{I('sh_out')}/Q!N{QROW['rev']}", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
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
notes = {"tpdcf": "三情境 DCF 推到目標時點（扣期間股利），依權重 25／50／25 加權；人民幣估值以港元兌人民幣換算", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 流通股數；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"{PXD} 收盤（Yahoo Finance 日線，單一來源）", "cons": "31 家券商平均，2026-12-04 當週（Longbridge 轉載）；範圍 10–61.24 港元；只作對照",
         "up": "", "upc": "", "tier": "五級固定規則", "val_rating": "僅依上檔空間級距", "gate_val": "同 CF 頁收支關卡 B（FY2026–FY2030 FCFF − 稅後利息 − 股利；稅後利息只算借款利息，未計類現金利息收入）", "gate_chk": "合計小於 0＝不通過；先看收支再看估值（原則第 63 條）", "rec": "收支關卡不通過且估值評等為買進或強力買進時為收支不足（原則第 63 條）；其餘＝估值評等"}
labs = {"tpdcf": "DCF 目標價（情境加權）", "tpcomp": "Comparable 目標價（P/S 主腿，情境加權）", "tp": "目標價（DCF 與 Comparable 加權）", "px": f"現價（{PXD} 收盤）", "cons": "市場共識目標價（2026-12-04，對照）",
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
put(RV, "A2", "FCFF 對 FY2028–FY2032 EBIT 利益率（不含其他利得）為線性，故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2032 利益率線性變動。現價隱含 EV 若為負，表示市值低於類現金加金融資產的淨額，利益率讀數是負值，僅說明市場未給營運事業正價值，不是可行的利益率。另列 Comparable 的隱含倍數與現價的對照。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（港元）"), ("eqt", "現價隱含股權價值（百萬人民幣）"), ("evr", "現價隱含企業價值 EV（扣類現金與金融資產，加借款、贖回負債、非控制權益；租賃依旗標）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 EBIT 利益率（不含其他利得）"), ("m0", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"), ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬人民幣）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-{I('cash_like')}-{I('fv_nc')}*{I('fv_hc')}+{I('debt0')}+{I('kl_liab')}+{I('lease')}*{I('lease_in')}+{I('nci_v')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"((({m})*PL!{c}{RBd['rev']}-{LINT})*(1-{I('tax')})+DCF!{c}{DB['da']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['wc']})*DCF!{c}$7")
    parts.append(f"(({m})*PL!{CL[9]}{RBd['rev']}-{LINT})*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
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
put(RC, "A2", "公司指引：只有定性（3Q26 稱 4Q26 營收與獲利可能持續承壓；無數值）。財報後共識目標價 32.09 港元（31 家，2026-12-04 當週），FY2026 每股盈餘共識 1.29 港元（兩者會計口徑未核實，可能不同）；營收與 FY2027 共識未找到。本頁以模型自身的 Q4 年增與 3Q26 年增對照，檢驗「持平於最新季」的假設是否被模型自己放大。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "共識（財報後）", "差距（模型 ÷ 共識 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, mod, note, fm in (("rev26", "合併營收", f"=PL!{CL[3]}{RBd['rev']}", "共識：未找到（財報後）", "#,##0.0"), ("oi26", "營業利益（含其他利得淨額）", f"=PL!{CL[3]}{RBd['oi']}", "共識：未找到；3Q26 營業損失 635 百萬人民幣為歷史首次", "#,##0.0"),
                              ("eps26", "EPS（人民幣）", f"=PL!{CL[3]}{RBd['eps']}", "共識 1.29 港元（2026-12-04 當週；口徑未核實），模型為人民幣", "0.00"), ("rev27", "合併營收", f"=PL!{CL[4]}{RBd['rev']}", "共識：未找到；模型為最新季水準持平反推", "#,##0.0"),
                              ("oi27", "營業利益（含其他利得淨額）", f"=PL!{CL[4]}{RBd['oi']}", "共識：未找到；模型利益率持平於 2026 年前三季", "#,##0.0"), ("eps27", "EPS（人民幣）", f"=PL!{CL[4]}{RBd['eps']}", "共識：未找到", "0.00"),
                              ("cx26", "資本支出", f"={I('capex26')}", "共識：未找到；1H26 公司揭露 18.0 十億", "#,##0"), ("cx27", "資本支出", f"=PL!{CL[4]}{RBd['rev']}*{I('capex_pct')}", "共識：未找到", "#,##0")):
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2026E" if k.endswith("26") else "FY2027E")
    put(RC, f"C{r}", mod, None, None, fm); put(RC, f"D{r}", "未找到"); put(RC, f"E{r}", "—"); put(RC, f"F{r}", note)
    r += 1
r += 1
RCR["gd"] = r
put(RC, f"A{r}", "公司指引：只有定性，無數值（3Q26：4Q26 營收與獲利可能持續承壓；Interested-party，只作對照）", BOLD)
r += 2
RCR["q4"] = r
put(RC, f"A{r}", "Q4 26E 年增（模型）vs 3Q26 年增（實績）：營銷、直播、其他服務", BOLD); r += 1
for k_, lab in (("oms", "線上營銷服務"), ("ls", "直播"), ("os", "其他服務"), ("rev", "合併營收")):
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
put(RC, f"A{r}", "共識平均目標價（2026-12-04 當週，31 家，港元）"); put(RC, f"D{r}", sg("cons_tp")[1], BLUE, None, "0.00"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", "Longbridge 轉載（網址見 facts_kuaishou.csv）；範圍 10–61.24 港元")
r += 2
RCR["klv"] = r
put(RC, f"A{r}", "分部加總對照（不進目標價）：非營運淨資產＋可靈增資估值，未計核心事業", BOLD); r += 1
_kps = f"{I('kl_usd')}*{I('fxu')}/{I('sh_val')}*{I('fxh')}"
put(RC, f"A{r}", "可靈增資投前估值折合每股（港元）"); put(RC, f"C{r}", f"={_kps}", None, None, "0.00"); put(RC, f"F{r}", "投前 150 億美元（媒體轉述）；投資人附 8% 單利贖回保護，這個價格高於普通股公允價值"); r += 1
put(RC, f"A{r}", "非營運淨資產每股（加回可靈贖回負債，港元）"); put(RC, f"C{r}", f"=Val!C{VR['nonop_ps']}+{I('kl_liab')}/{I('sh_val')}*{I('fxh')}", None, None, "0.00"); put(RC, f"F{r}", "可靈改以估值計入時，贖回負債不再另扣"); r += 1
put(RC, f"A{r}", "分部加總每股：可靈依 kl_hc 打折（港元）"); put(RC, f"C{r}", f"=C{r - 1}+C{r - 2}*{I('kl_hc')}", None, None, "0.00"); put(RC, f"F{r}", "核心廣告與直播以 0 計；只說明資產面的下檔支撐，不是目標價"); r += 2
RCR["rv"] = r
put(RC, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
SOL_OK = bool(SOL) and abs(SOL["tp"] - sg("px")[1]) < 0.01 * sg("px")[1]   # 股權價值下限與同業比較都不隨資本支出變動，單一變數可能到不了現價
RCR["solve_key"] = r
put(RC, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC, f"C{r}", SOL["label"] if SOL else "待 sens_kuaishou.py 反解"); put(RC, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
r += 1
RCR["solve_val"] = r
put(RC, f"A{r}", "反解值（整本以 LibreOffice 重算，割線法）"); put(RC, f"C{r}", (SOL["x"] if SOL_OK else "到不了現價") if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL_OK else None); put(RC, f"D{r}", SOL["base"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC, f"E{r}", "=IF(ISNUMBER(C{0}),C{0}/D{0}-1,\"\")".format(r), None, None, "0.0%"); put(RC, f"F{r}", "C＝反解值、D＝基準、E＝相對基準" if SOL_OK or not SOL else "單靠這一項到不了現價：現金流折現的股權價值以 0 為下限，同業比較不隨這個變數變動")
r += 1
RCR["solve_chk"] = r
put(RC, f"A{r}", "反解後加權目標價（核對：應等於現價）" if SOL_OK or not SOL else "這一項再惡化時加權目標價的下限（高於現價）"); put(RC, f"C{r}", SOL["tp"] if SOL else None, None, None, "0.00"); put(RC, f"D{r}", f"=Val!B{VR['px']}", None, None, "0.00"); put(RC, f"F{r}", "本列為重算靜態值，In 頁改動後須重跑敏感度與反解腳本")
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
    put(RC, f"{c_}{SB['shv']}", f"=MAX(0,{c_}{SB['eqv']})/{I('sh_val')}*{I('fxh')}", None, None, "0.00")
    put(RC, f"{c_}{SB['d12']}", f"={c_}{SB['shv']}*(1+Val!$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
put(RC, f"E{SB['pv']}", "股票薪酬加回＝占營收比 x 營收，加到 FCFF（FY2026 取 Q4 約四分之一年）；永續價值同比例")
RCR["sbc_tp"] = r
put(RC, f"A{r}", "DCF 目標價（股票薪酬加回，情境加權）"); put(RC, f"B{r}", f"={I('tpw_A')}*B{SB['d12']}+{I('tpw_B')}*C{SB['d12']}+{I('tpw_C')}*D{SB['d12']}", None, None, "0.00"); put(RC, f"E{r}", "對照：標準 DCF 目標價見 Val 頁；不進加權目標價"); r += 1
RCR["sbc_tp2"] = r
put(RC, f"A{r}", "加權目標價（以加回後 DCF 代入，診斷對照）"); put(RC, f"B{r}", f"={I('w_dcf')}*B{RCR['sbc_tp']}+(1-{I('w_dcf')})*Val!B{VR['tpcomp']}", None, None, "0.00"); put(RC, f"E{r}", "只作對照"); r += 2
# ---- Val 頁 DCF↔Comparable 落差分解（G12 第 3 條；全部公式，須在 Recon 的 SB 列號定案後寫入）----
_ttm = f"C{VR['ttm_t']}"
_fx = I('fxh'); _sh = I('sh_val'); _sb = I('sh_out')   # P/S 主腿除以流通股數，DCF 除以稀釋股數
put(V, f"B{VR['gp_gap']}", f"=C{VR['ps_ps']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_sbc']}", f"=Recon!C{SB['shv']}-C{VR['shvf']}", None, None, "0.00")
put(V, f"B{VR['gp_lev']}", f"=-{I('comp_nci')}*({I('nci_v')}+{I('kl_liab')})/{_sb}*{_fx}-C{VR['nonop_ps']}", None, None, "0.00")
put(V, f"B{VR['gp_rerate']}", f"=B{VR['ps_med']}*(B{VR['rel']}-B{VR['own_ratio']})*{_ttm}/{_sb}*{_fx}", None, None, "0.00")
put(V, f"B{VR['gp_mult']}", f"=B{VR['own_ratio']}*B{VR['ps_med']}*{_ttm}/{_sb}*{_fx}-(Recon!C{SB['shv']}-C{VR['nonop_ps']})", None, None, "0.00")
put(V, f"B{VR['gp_time']}", f"=C{VR['shvf']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_chk']}", f"=B{VR['gp_sbc']}+B{VR['gp_lev']}+B{VR['gp_rerate']}+B{VR['gp_mult']}+B{VR['gp_time']}-B{VR['gp_gap']}", None, None, "0.000")
put(V, f"B{VR['gp_dcfmult']}", f"=(C{VR['dcf12']}/{_fx})*{_sh}/{_ttm}", None, None, "0.00")
for _k in ("gp_sbc", "gp_lev", "gp_rerate", "gp_mult", "gp_time"):
    put(V, f"E{VR[_k]}", {"gp_sbc": "＝Recon 頁加回版每股價值（情境 B，評價日）− 標準 DCF 加權用每股價值（G12 第 3 條）", "gp_lev": "＝− 情境 B 非營運資產每股（DCF 含、P/S 主腿不加；P/S 主腿 v0.3 起不扣非控制權益與贖回負債）",
                          "gp_rerate": "＝同業中位 P/S x (rel_mult − 現行本公司÷同業中位) x 目標時點 TTM 營收 ÷ 股數；rel_mult＝In 頁相對倍數", "gp_mult": "＝現行 P/S（本公司÷同業中位 x 同業中位）x 目標時點 TTM 營收 ÷ 股數 − 加回版 DCF 企業價值每股（含下限）",
                          "gp_time": "＝加權用每股價值（評價日）− DCF 推到目標時點並扣股利"}[_k])
put(RC, f"A{r}", "未找到：財報後營收與 FY2027 共識、可靈 3Q26 單季營收、AI 推論成本金額與 GPU 數量、影片生成單位成本（待 AI供應鏈 登錄）、折舊年限、第二個股價來源、官方中國 10 年期國債收盤值（見研究包第 9 節）。")
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。聯動與組合案（G2 第 2 條）：單一成本側的高價案是上界，價格與成本聯動案、模型組合案另列。In 頁改過而未重跑時模型狀態顯示 STALE。kl_hc 不另列：只影響 Recon 頁的分部加總對照，與目標價無關。", None)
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
SENS_DEF.append(("rel_adj,geo", "低", {"rel_adj": RMG["geo_base"]}, "相對倍數取 PS 與 PSG 兩讀數幾何平均（v0.2 做法，未夾在歷史範圍內）", f"rel_adj＝{RMG['geo_base']:.3f}"))
SENS_DEF.append(("rel_adj,comp_nci", "低", {"rel_adj": RMG["geo_base"], "comp_nci": 1}, "同業比較整套用 v0.2 做法（幾何平均相對倍數，並扣非控制權益與贖回負債）", f"rel_adj＝{RMG['geo_base']:.3f}；comp_nci＝1"))
SENS_DEF.append(("m_ebitda,q3", "低", {"m_ebitda": M_Q3}, "EBITDA 利益率永久停在 3Q26 單季", f"m_ebitda＝{M_Q3:.3f}"))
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
    put(SE, f"G{r}", "重算值（sens_kuaishou.py）" if cs else "未重算")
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
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_kuaishou.py）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
fp_val = sum(((i_ % 7) + 1) * row_[4] for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR)
BUILD_ID = "kuaishou-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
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
def _tier(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"
DIR_UNDET = False      # v0.3：PSG 讀數停用，只剩一個讀數；方法選擇的影響改在 A51 並列
_cs = (SENS or {}).get("cases", {})
_alt = lambda key: (lambda x: f"{x['tp']:.2f} 港元（{x['tp'] / sg('px')[1] - 1:+.1%}，估值評等 {_tier(x['tp'] / sg('px')[1] - 1)}，投資建議 {x['rec']}）" if x else "待重跑")(_cs.get(key))
ALT_TXT = ("方法選擇會改變評等，兩種結果並列。基準：成長調整後讀數停用、相對倍數取歷史 PS 讀數 " + f"{RMG['ps_reading']:.3f}" + "，加權目標價 " + (f"{SENS['base_tp']:.2f} 港元（{SENS['base_tp'] / sg('px')[1] - 1:+.1%}，估值評等 {_tier(SENS['base_tp'] / sg('px')[1] - 1)}）" if SENS else "待重跑")
           + "。改取兩讀數幾何平均 " + f"{RMG['geo_base']:.3f}：{_alt('rel_adj,geo|低')}；夾在近 20 季最低 {RMG['sens']['ps_low']:.3f}：{_alt('rel_adj|低')}；同業比較整套用 v0.2 做法：{_alt('rel_adj,comp_nci|低')}；企業價值改回以 0 為下限：{_alt('ev_floor|高')}。"
           + "停用的理由：成長比用 3% 除以 27.5% 算出，而模型 FY2027 營收年減約 5%，成長為負時讀數沒有意義；停用後加權目標價高於現價，但收支關卡不通過，所以不能列買進。")
put(RD, "A1", FX("快手（1024）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), f"（本版未預設投資觀點；Tokenomics 快照 {TKV}）"))
put(RD, "A2", f"v{VER}（{BUILDDATE.isoformat()}）改八處：(1) EBITDA 利益率由近四季 11.8% 改為 2026 年前三季 9.8%，第四季改為 3Q26 單季 3.3%，和公司『第四季可能持續承壓』一致；(2) 相對倍數停用成長調整後讀數，只用歷史 PS 讀數；(3) 同業比較不再扣非控制權益與可靈贖回負債，並除以流通股數；(4) 可靈推論成本乘 0.7，避免自有 GPU 重複計算；(5) NOPAT 扣租賃利息；(6) 折舊改直線法；(7) 共識目標價更新為 2026-12-04 的 32.09 港元，並補可靈增資估值對照；(8) 企業價值不再以 0 為下限，營運事業燒掉的現金從股權扣，股權價值本身仍不低於 0。逐項影響見 README.md。命題與結構：命題＝原型 A（按廣告計價）的單位經濟：用戶日、廣告負載、點擊率、每次點擊價格；營收分類＝線上營銷服務、直播、其他服務（IFRS 8 營運分部為國內／海外，營收按服務類型分列；詳見 segments.json）；可靈 AI 為其他服務中獨立的 AI 增量項（營收與推論成本分列）。DCF（標準 FCFF）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%，三情境只在 AI 驅動分化。貨幣：模型以人民幣計算，目標價以 In 頁港元兌人民幣轉為港元。無風險利率讀 CN（現金流人民幣，G11 第 5 條，Interested-party）。不適用項目：算力與 Wattonomics、三層協調（非 Siliconomics 覆蓋）；廣告端推論成本只讀 Tokenomics v22.6（類比），可靈影片生成成本不在 Tokenomics，為 Assumed，待 AI供應鏈 登錄。")
put(RD, "A3", FX("命題：快手的核心廣告與直播正在縮小，可靈 AI 是主要成長線，但還補不上缺口。3Q26 營收年減 11.1%（線上營銷 −11.1%、直播 −19.0%），EBITDA 利益率前三季合計 9.8%，第三季單季只剩 3.3%，公司說第四季可能持續承壓；同時 2026 年資本支出約 ", T0(f"PL!{CL[3]}{PR['B']['capex']}/1000", "0.0"), " 十億人民幣，折舊隨後上升。",
                 "模型情境 B 因此假設 FY2027 營收再減 ", T0(f"1-PL!{CL[4]}{PR['B']['rev']}/PL!{CL[3]}{PR['B']['rev']}", "0.0%"), "，FY2028–FY2032 平均 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "（Assumed），所以營運事業在基準情境的價值是負的（企業價值 ", T0(f"{Vv('ev', 'C')}/1000", "#,##0.0"), " 十億人民幣），燒掉的現金從股權扣。",
                 "市場的看法：現價隱含企業價值約 ", T0(f"RevDCF!B{RVR['evr']}/1000", "0.0"), " 十億人民幣，也就是只付了淨金融資產的錢，營運事業與可靈幾乎沒有價格；我們的基準情境比市場", e(f'IF({Vv("ev", "C")}<RevDCF!B{RVR["evr"]},"更悲觀","樂觀")'), "（", T0(f"{Vv('ev', 'C')}/1000", "+0.0;-0.0"), " 對 ", T0(f"RevDCF!B{RVR['evr']}/1000", "+0.0;-0.0"), " 十億人民幣）。",
                 "差異來自兩處：可靈成功的情境 A（權重 25%）目標價 ", T0(Vv("t_A"), "0.00"), " 港元，以及同業比較認為營收仍值歷史折價後的 P/S ", T0(Vv("ps_x"), "0.00"), " 倍。結論：加權目標價 ", T0(Vv("tp"), "0.00"), " 港元，上檔 ", T0(Vv("up"), "+0.0%;-0.0%"), "，但五年現金收支合計為 ", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣，投資建議為", e(Vv("rec")), "。"))
put(RD, "A4", FX("核心問題：FY2032E 的 AI 淨效果（營收層）三情境為 ", T0(Vv("ai_net"), "#,##0"), "／", T0(Vv("ai_net", "C"), "#,##0"), "／", T0(Vv("ai_net", "D"), "#,##0"), " 百萬人民幣（A／B／C），其中可靈 AI 營收 ",
                 T0(Vv("kl_B"), "#,##0"), "／", T0(Vv("kl_B", "C"), "#,##0"), "／", T0(Vv("kl_B", "D"), "#,##0"), "，可靈淨貢獻（扣推論與其他變動成本）",
                 T0(Vv("kn_B"), "#,##0"), "／", T0(Vv("kn_B", "C"), "#,##0"), "／", T0(Vv("kn_B", "D"), "#,##0"), "；廣告端損益平衡 R* 基準 ", T0(f"PL!{CL[9]}{PR['B']['rstar']}", "0.00"), "。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 港元（",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤，單一來源）；"+"收支合計 ", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（港元）。"))
put(RD, "A7", FX("觀察二：現價隱含企業價值 ", T0(f"RevDCF!B{RVR['evr']}", "#,##0"), " 百萬人民幣（負值＝市值低於類現金與金融資產淨額），隱含 FY2028–FY2032 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，模型為 ",
                 T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "；3Q26 EBITDA 利益率單季僅 ", T0(f"Q!K{QROW['ebitda_x']}/Q!K{QROW['rev']}", "0.0%"), "，第四季沿用，FY2027 起取 2026 年前三季平均 ", T0(I("m_ebitda"), "0.0%"), "。"))
put(RD, "A8", FX("觀察三：FY2032E 廣告端推論成本情境 B ", T0(f"PL!{CL[9]}{PR['B']['inf']}", "0.0"), " 百萬人民幣，占線上營銷服務 ", T0(f"PL!{CL[9]}{PR['B']['inf']}/PL!{CL[9]}{PR['B']['oms']}", "0.00%"),
                 "，在三個單價級距間差距小；可靈推論成本 ", T0(f"PL!{CL[9]}{PR['B']['kinf']}", "#,##0"), " 百萬人民幣（Assumed 比例 x 營收），才是推論成本的主要承重。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 港元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "（G12 第 3 條，合計核對 ", T0(Vv("gp_chk"), "0.000"), "）。"))
put(RD, "A10", FX("觀察五：FY2026E 營收 ", T0(f"Recon!C{RCR['rev26']}", "#,##0"), " 百萬人民幣，9M26 實績占 ", T0(f"Recon!C{RCR['h1v'] + 1}", "0.0%"), "；模型 Q4 年增（營銷 ", T0(f"Recon!C{RCR['q4']+1}", "0.0%"), "、直播 ", T0(f"Recon!C{RCR['q4']+2}", "0.0%"),
                  "）設為持平於 3Q26 年增（", T0(f"Recon!D{RCR['q4']+1}", "0.0%"), "、", T0(f"Recon!D{RCR['q4']+2}", "0.0%"), "）；公司只給定性指引，財報後營收共識未找到。"))
put(RD, "A11", FX("橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）。AI 淨效果三情境分化；可靈成長與推論成本比、DAU 與利益率路徑為 Assumed。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，港元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "（加回版 DCF − 標準 DCF；P/S 主腿是股權口徑、不扣股票薪酬）＋槓桿項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含非營運淨資產每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "，P/S 主腿不加淨現金）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"),
                  "）；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍。"))
put(RD, "A13", "情境分化依據：A／B／C 只在 AI 驅動分化——FY2032 AI 帶動營銷消耗占比（A 50%／B 40%／C 40%）、其每用戶日營收相對值 R（1.10／1.03／0.90）、被分流用戶日占比（0%／3%／8%）、可靈 FY2027 營收年增（80%／50%／20%）與 FY2032 年增（12%／8%／0%）、可靈推論成本占其營收比（40%／70%／100%）。依據：公司只揭露 4Q25 AIGC 帶動營銷支出約 40 億人民幣、可靈 1Q26 營收逾 6.5 億、2Q26 逾 8.5 億、1H26 年增接近 250%（均為 Interested-party，非隨機對照，下限值），無可靈毛利與 GPU 成本；分化幅度為判斷，不是觀測值。直播、其他服務（不含可靈）的成長三情境相同。權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格的偏離：(1) 營收分類為營運分部以外的服務類型分列（IFRS 8 營運分部為國內／海外），見 segments.json；(2) 其他利得淨額（近四季 2,285 百萬人民幣）不含在 EBITDA 與 DCF 現金流，另以金融資產比率預測並列入營業外，金融資產與類現金已在股權橋；(3) 比率參數（EBITDA 利益率、營業成本率、稅率）稅率與營業成本率持平於近四季、EBITDA 利益率取 2026 年前三季，收斂與回升只放敏感度（G2 第 3 條；G3 第 1 條：營業利益率 FY2023 5.7%、FY2024 12.0%、FY2025 14.5% 逐年上升，但 2026 年 1Q 至 3Q 降為 10.7%、10.6%、−2.0%，FY2021、FY2022 為淨損失，無穩定規模經濟趨勢可延伸），3Q26 單季 EBITDA 利益率 3.3% 沿用到第四季；(4) FY2027 營收以「3Q26 水準持平」反推（3Q26 x FY2025 ÷ 3Q25），而非另設成長率：不外推改善也不外推惡化，但因此 FY2027 營銷與直播營收較 FY2026E 分別下降約 8% 與 3%（公式見 In 頁 cpc_g27、ls27_g）；(5) 北京可靈贖回金融負債 15,359 百萬人民幣視為債務類求償權，只在 DCF 股權橋扣一次，2026-10-30 增資 19,802 百萬人民幣的現金與負債同額進出不另計；若投資人股權價值高於贖回負債帳面（投前估值 15 十億美元、持股約 16.5%），模型低估其求償，未建模；(6) 租賃負債 12,060 不計入淨債務（使用權資產折舊留在成本，租賃利息另從 NOPAT 扣），lease_in 旗標列敏感度；(7) 同業只有 6 家且 3 家價格日早於現價日，不足 8 家不做迴歸；(8) 股價與港元兌人民幣皆為單一來源。")
put(RD, "A15", "不適用：算力與 Wattonomics、Tokenomics 自用 AI 讀法 2（快手自建模型，廣告端推論成本在命題模組，只讀 Tokenomics 全成本，標類比）；三層協調（Coord 頁、C0、兩個讀數）：非 Siliconomics 覆蓋；對帳中兩讀數目標價不適用；新次產業樣板節（G11 第 10 條）不適用於本公司。")
put(RD, "A16", "已知限制：可靈 AI 3Q26 單季營收與 FY2025 以前單季值、影片生成成本與 GPU 數量、AIGC 營銷消耗各期值、折舊年限、財報後營收共識、第二個股價來源與港元兌人民幣收盤匯率、官方中國 10 年期國債收盤值、FY2021–FY2023 分類營收與營業利益均未找到（見 research_kuaishou.md 第 9 節）；3Q26 營業損失 635 百萬人民幣含較高的行政與研發費用，是否一次性公司未說明；北京可靈贖回權與 2031 年上市期限的法律條款只見媒體轉述。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家（Val 同業表逐家標示）。逾期倍數仍列入同業中位數，下次改版更新。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("In→PL", "用戶日、廣告負載、點擊率、每次點擊價格、AI 帶動占比、R、分流", "線上營銷服務（基礎＋侵蝕＋增量）", "分流↑→營收↓；R 高於 1 且占比↑→營收↑"),
       ("In→PL", "AI 帶動占比、呼叫數、token 數、單價級距（Tokenomics）、匯率、路由比例", "廣告端推論成本", "用量或單價↑→成本↑，計入營業成本"),
       ("In→PL", "可靈 3Q26 假設、季增、FY2027／FY2032 年增、推論成本比、其他變動成本比", "可靈營收、推論成本、EBITDA 增量", "營收↑且成本比↓→AI 淨貢獻↑；成本比＞1−變動成本比時為負"),
       ("In→PL", "直播、其他服務（不含可靈）的最新季水準持平與 FY2028 起成長", "直播與其他服務營收", "FY2027 反推 3Q26 水準；之後線性收斂"),
       ("In→PL", "2026 年前三季 EBITDA 利益率、AI 邊際流入流出、折舊年限、資本支出", "EBITDA、折舊攤銷、營業利益", "利益率持平；資本支出↑→折舊↑→EBIT↓"),
       ("PL→DCF", "EBIT、折舊、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊−資本支出−營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡"),
       ("Val→Sens", "每個有區間的輸入", "加權目標價相對基準", "一次改一個輸入，整本重算")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（Yahoo Finance 日線，資料檔 closes_{FN.PX.DATE}.csv，單一來源）；港元兌人民幣 {FN.FXH:.4f}（美元兌港元 {FN.PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {FN.PXUSDCNY['rate']:.4f}，{FN.PXUSDHKD['date']} 收盤）；中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，Trading Economics，非官方收盤、單一來源）；同業 P/S（META、PINS、RDDT、騰訊、百度、微博）{PXD} 現價口徑，資料日逾期 {PSP['n_stale']} 家；β 為 2026-10-15 頁面（已過時），共識目標價為 2026-12-04 當週；最新財報 3Q26（2026-11-19 發布），截至 {DATADATE.isoformat()} 無新季度實績。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 港元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負："
                  , e(f'IF({Vv("ev","C")}<0,"是","否")'), "（情境 B 企業價值 ", T0(Vv("ev", "C"), "#,##0"), " 百萬人民幣）；現價隱含企業價值為負：", e(f'IF(RevDCF!B{RVR["evr"]}<0,"是","否")'), "（",
                  T0(f"RevDCF!B{RVR['evr']}", "#,##0"), " 百萬人民幣）；情境 B、C 企業價值為負時照數從股權扣，不以 0 為下限（舊版做法列在 Sens「ev_floor 高」案）；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'),
                  "）；FY2027 營收與營業利益對公司指引：公司只給定性指引（4Q26 營收與獲利可能持續承壓），無數值，故不適用 10% 界線，改以模型 FY2027E 營收對 FY2026E 的增減 ", T0(f"PL!{CL[4]}{PR['B']['rev']}/PL!{CL[3]}{PR['B']['rev']}-1", "+0.0%;-0.0%"),
                  "、營業利益 ", T0(f"PL!{CL[4]}{PR['B']['oi']}", "#,##0"), " 百萬人民幣對照。診斷：市值接近或低於類現金加非流動金融資產扣借款與贖回負債後的淨額（企業價值趨近零甚至為負），故估值主要由資產負債表承重；"
                  "營運事業的現金流在基準（前三季利益率、資本支出占營收 13%、折舊隨資本支出上升）下接近零或為負，情境 B、C 的 DCF 每股價值因此等於淨金融資產減去燒掉的現金，不是建模錯誤（恆等式與分部對帳為零），而是 3Q26 營業損失、營收年減 11% 與 AI 資本支出高峰是否為暫時的經濟判斷；"
                  "Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "），與 DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍的落差即 Val 頁落差分解。"))
put(RD, "A31", "(1) 4Q26 營銷與直播營收年減幅擴大，或 EBITDA 利益率低於 3Q26 單季 3.3%：以前三季平均為準的基準失效。(2) 可靈 AI 披露毛利、GPU 成本或單季營收後與 Assumed 顯著不同；北京可靈重組、分拆上市或贖回條款變動。(3) 折舊年限與 Q4 26E 資本支出公布後與 Assumed 顯著不同。(4) 港元兌人民幣與股價第二來源核對後與本版差超過 2%。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("營銷預算被 AI 原生入口與競爭者分流", "是（情境分流 λ）", "DAU 近兩年未降，但每 DAU 時長下降、3Q26 營銷營收年減 11%", "營銷營收年增、DAU 與時長"),
         ("AI 素材使單位消耗價值降低", "是（R 與占比，情境 C）", "公司只稱 AIGC 帶動消耗約 40 億，無對照組", "AIGC 帶動消耗與單位價格"),
         ("可靈推論成本與價格戰", "是（推論成本比 Assumed，情境 C 為 100%）", "Tokenomics 無影片生成名稱；北京可靈 FY2025 淨損失約 19 億", "可靈營收、毛利披露"),
         ("資本支出與折舊上升壓縮利益率", "是（capex 與折舊年限）", "1H26 資本支出 180 億，折舊 3Q26 單季較 1Q26 增 42%", "資本支出、折舊攤銷"),
         ("直播營收持續下降", "是（FY2027 反推、FY2028 起 Assumed）", "3Q26 年減 19%，降幅擴大", "直播營收年增"),
         ("北京可靈贖回權（8% 單利，2031 年）", "部分（以帳面負債扣除）", "投資人持股約 16.5%，上市不成則可要求回購", "可靈上市進度")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/20261229_快手個股模型_v{VER}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（PS 與 PSG，方法 v2；2026-12-24 補充規則）：基準取 PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "（近 20 季相對 P/S 中位）。PSG 讀數 ", T0(Vv("rm_psg"), "0.000"), " 停用：",
                  f"成長比 {_GR['value']:.3f}＝本公司 TTM 營收年增 {_GR['company_g']:.1%} ÷ 同業中位 {_GR['peer_median_g']:.1%}（{_GR['quarter']} 季同業 {_GR['n_peers']} 家：{'、'.join(_GR['peers_used'])}），但 DCF 用的 FY2027 營收年增是 ", T0(f"PL!{CL[4]}{PR['B']['rev']}/PL!{CL[3]}{PR['B']['rev']}-1", "0.0%"),
                  "；成長低於 2% 或為負時，成長調整後的倍數沒有意義。舊做法的兩讀數幾何平均 ", T0(Vv("rm_geo"), "0.000"), " 低於近 20 季最低值 ", f"{RMG['sens']['ps_low']:.3f}", "，列在 Sens 對照。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 港元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 港元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 港元；股票薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived），主模型已計為費用，加回讀數只作對照，不進加權目標價。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（"+PXD+" 現價口徑，資料日早於現價日者標逾期）乘相對倍數乘目標日 TTM 營收，除以流通股數，再以港元兌人民幣換算。敏感度四案（只用 PS、只用 PSG、低案、高案）套用在 P/S 主腿，另加「同業 P/S＝資料庫最近一季中位」案（G7，即 ps_med_in 高案）。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 "+PXD+" 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者於 Val 同業表標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。敏感度加一案：同業 P/S＝資料庫最近一季中位。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：快手現金流為人民幣，讀 software_ai/data/market_params_"+FN.PX.DATE+".json 的 CN＝"+f"{RF['value']:.2%}（{RF['date']}，{RF['tag']}：Trading Economics 讀數，單一來源，非中債官方收盤）；ERP 5%，β＝0.67 x 1.27 ＋ 0.33（Blume）；稅後負債成本以借款票面與 8% 贖回報酬依規模加權。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：(1) 影片生成每秒算力成本與可靈單位推論成本（Tokenomics v22.6 無此名稱；本模型以營收比 Assumed）；(2) 快手公開的 AI 需求端證據：4Q25 AIGC 帶動營銷支出約 40 億人民幣、可靈 AI 營收 3Q25 逾 3 億、4Q25 3.4 億、1Q26 逾 6.5 億、2Q26 逾 8.5 億（均為 Interested-party 下限或單季值），待依共用規則第 13 條經交流送出；送出前只作敏感度並標『待 AI供應鏈 登錄』。")
put(RD, "A48", "未找到／未查（缺哪個數字）：可靈 3Q26 單季營收（公司未揭露）；影片生成單位成本與 GPU 數量；FY2021–FY2023 分類營收與營業利益（缺 AR2022／AR2023 內頁）；折舊年限；財報後營收與 FY2027 共識、第二個 β 來源；第二個股價來源；NTM 營收共識（本公司與同業，未取得）；中債官方 10 年期收盤。其餘事實與來源逐列見 facts_kuaishou.csv。")
put(RD, "A49", "量測到的事實（Verified，來源逐列見 Q 頁與 facts_kuaishou.csv）：季度與年度財報、資產負債表、股數、回購、借款、資本支出（FY2025、1Q26–3Q26）、DAU；自訂假設（Assumed，區間見 In 頁）：用戶日成長、廣告分解因子、情境 R／占比／分流、可靈 3Q26 與成長與成本比、呼叫數、各項成長與利益率區間、資本支出與折舊年限、營運資金、ERP、永續成長率、情境權重；Analogy：Tokenomics token 與單價級距；Derived：由事實計算的近四季比率與反推值；Interested-party：公司揭露之 AI／可靈 KPI、指引、共識、無風險利率。")
put(RD, "A51", ALT_TXT)
put(RD, "A50", "（v0.1 紀錄）2026-11-30 同版重建（獨立核對必修項，版號與檔名不變）：(G9) 情境 B、C 的 DCF 企業價值為負，加權用每股價值以 MAX(0, EV) 計、原始 EV 與每股價值照列（Val 頁加權用企業價值與加權用每股價值兩列；In 頁 ev_floor 預設 1、可撤回，Sens 有『ev_floor 低』案），永續價值占 EV 在 EV ≤ 0 時顯示 N/M；"
                  "3Q26 資本支出改用公告原文 2,900（Verified），Q4 26E 維持 6,000 假設，FY2026E＝1Q26＋2Q26＋3Q26 實績＋Q4 假設；DCF↔Comparable 落差分解依 G12 第 3 條改為股票薪酬、槓桿、相對倍數重估、倍數與口徑、時點五項（全部公式）；Val 頁新增『入不敷出判定』列；"
                  "相對倍數改讀共用工具方法 v2（人民幣口徑年增、同業 ≥3 家的成長比）；收支關卡的稅後淨利息只算借款利息、未計類現金利息收入（保守）；庫藏股說明改為公告原文（已註銷全部回購股份、未持有庫藏股）；PL 頁 u 單位標為每千用戶日、CPC 為每千次點擊。")
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 44, 45, 46, 47, 48, 49, 50]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_kuaishou.py → data/facts_kuaishou.csv、research_kuaishou.md"), ("Tokenomics 快照", f"data/tokenomics_snapshot_v22.6.json（{TKV}；import_tokenomics.py --check 通過）"),
                              ("官方資料", "快手業績公告與簡報（4Q24–3Q26）、2025 年報、2026 中期報告、HKEX 公告；URL 見 facts_kuaishou.csv 出處欄"), ("現價與匯率", "software_ai/data/px/closes_20261202.csv（Yahoo Finance 日線，2026-12-02）"),
                              ("利率與 β", "software_ai/data/market_params_20261202.json（CN）、StockAnalysis 統計頁"), ("同業與歷史倍數", "StockAnalysis ratios 頁（data/relmult_hist/raw、peer_ps.d/20261202/kuaishou.csv、out/kuaishou.json）")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
