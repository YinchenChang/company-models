#!/usr/bin/env python3
"""阿里巴巴集團（港交所 9988；美國 ADS BABA）個股模型 v0.2：命題（AI 雲收入能否撐起資本支出；電商利潤率路徑）＋營收分部
（電商集團〔中國電商／淘天、中國即時零售、國際電商、全球批發〕、AI 雲與算力服務、AI 實驗室與應用〔通義千問／千問 App〕、所有其他）
＋雲端資本支出與折舊滾動（與 Tokenomics 單位成本口徑對照）→ 損益 → DCF／P/S 主腿 → 目標價（港元，每股普通股）。

用法：
  python3 software_ai/alibaba/build_alibaba.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_alibaba.py 逐案整本重算用）
本版未預設投資觀點。金額＝百萬人民幣（US GAAP），會計年度結束於 3 月 31 日（FY2027＝2026-04～2027-03）；每股值先以人民幣算、再以 In 頁港元兌人民幣轉為港元。
歷史數字取自 facts_alibaba.py（同一份資料寫出 data/facts_alibaba.csv）。樣板：software_ai/tencent/（整家公司、港股、人民幣報表）。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_alibaba as FN  # noqa: E402

VER = "0.2"
PXDATE = FN.PXDATE
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 21)
BUILDDATE = datetime.date(2026, 12, 24)
FYE27 = datetime.date(2027, 3, 31)
VDATE = os.environ.get("VDATE", "20261224")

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
SNAPF = "tokenomics_snapshot_v22.6.json"
SNAP = json.load(open(os.path.join(HERE, "data", SNAPF), encoding="utf-8"))
TKV = SNAP["source"]["version"]
TKI = SNAP["items"]
RMG = FN.RMG
PSP = FN.PSP
RF = FN.PXRF
_G = "GB300 NVL72"
tk_cx = {c: TKI["IF_CapexTotal"]["values"][_G][c] for c in ("低成本", "基準", "高成本")}
tk_he = {c: TKI["IF_HoldEcon"]["values"][_G][c] for c in ("低成本", "基準", "高成本")}
tk_hold = {c: tk_he[c] / tk_cx[c] for c in tk_cx}
tk_rev = TKI["L1_RevPerGW25"]["values"]
tk_turn = tk_rev / tk_cx["基準"]

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "Hist", "PL", "DCF", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
YRS = ["FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E", "FY2033E"]
C0 = 3
CL = [L(C0 + i) for i in range(10)]  # C..L；j=3 ＝ FY2027E（上半年實績＋下半年預測）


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
SG_ = FN.SEG
def qsum(k, a, b): return sum(v for v in QD[k][a:b] if v is not None)
TTM = lambda k: qsum(k, 4, 8)
SBC_PCT = TTM("sbc") / TTM("rev")
COGS_PCT = TTM("cogs") / TTM("rev")
TAX26 = FN.YDATA["y_tax"][1][2] / FN.YDATA["y_pbt"][1][2]
H1 = lambda k: SG_[k][2] + SG_[k][3]
M_ECG_Q2 = SG_["e_ecg"][3] / SG_["ecg"][3]
M_OTH_H1 = (SG_["e_oth"][2] + SG_["e_oth"][3]) / H1("oth")
SEGSUM_H1 = sum(H1(k) for k in ("ecg", "cloud", "ail", "oth"))
ELIM_PCT = H1("elim") / SEGSUM_H1
UE_PCT = (H1("e_unal") + H1("e_elim")) / H1("srev")
AMORT_PCT = (QD["amort"][6] + QD["amort"][7]) / H1("srev")
CMR_H1O, CMR_H2O = 168179, 102664 + 73024     # 舊分部口徑 FY2026 CMR：上半年、下半年（FY26Q2、FY26Q4 公告）
SG = FN.SINGLE
OTHER_TREAS = SG["liq"][1] - SG["cash"][1] - SG["sti"][1]
DEBT_BV = sum(SG[k][1] for k in ("cbb", "ncbb", "notes_bv", "conv_bv", "exch_bv"))   # 帳面值（公司『總債務』定義）
NOTES_P = SG["notes_usd"][1] * SG["fxu_bs"][1] + SG["notes_rmb"][1]   # 面額（DCF 規格第 3a 節：債務用面額）
CONV_P = SG["conv_bv"][1] + SG["conv_disc"][1]
EXCH_P = SG["exch_hkd"][1] * SG["fxh_bs"][1]
DEBT0 = SG["cbb"][1] + SG["ncbb"][1] + NOTES_P + CONV_P + EXCH_P
SH_POST = SG["sh_basic_h1"][1] * 2 - SG["sh_basic_q2"][1] + SG["placing"][1]   # 配售前基本股數＋配售（Derived，下界）
DIL_Q2 = SG["sh_dil_q2"][1] - SG["sh_basic_q2"][1]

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
    IN_ROWS.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, note, fmt), __file__, has_src2=False))


def sg(key):
    return FN.SINGLE[key]


SNAPSRC = f"data/{SNAPF}（Tokenomics {TKV}，import_tokenomics.py --check 重現）"
SQ2 = FN.SRC["FY27Q2"]
QKEYS_ORDER = ["rev", "cogs", "pd", "sm", "ga", "amort", "gwimp", "ogain", "oi", "invinc", "intexp", "othinc", "pbt", "tax", "eqm", "ni", "ni_att",
               "sbc", "ebita", "dep", "ebitda", "ebit_x", "capex", "ocf", "fcf"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW

sec("A. 日期、現價、股數與資產負債（DCF 規格 v1.1.4 第 3a 節取數規則）")
inp("data_date", "資料截止日（最新財報＝FY27Q2，2026-09 季，2026-11-19 發布）", "日期", None, DATADATE, None, "Derived", "最新季度實績 FY27Q2；2026-12-21 前無新季度實績（G14 第 5 點）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{FN.CLOSES_EXTRA} 價格日（Yahoo Finance 日線收盤）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "FY27Q2 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye27", "FY2027 會計年度結束日", "日期", None, FYE27, None, "Verified", "會計年度結束於 3 月 31 日")
inp("px", f"現價（9988.HK，{PXD} 收盤，港元／股）", "港元", None, sg("px")[1], None, "Verified", sg("px")[5], f"Yahoo Finance 日線收盤（未還原股利）；單一來源；ADS 對照：{sg('px_ads')[1]:.2f} 美元 ÷ 8 x 美元兌港元＝{sg('px_ads')[1] / 8 * FN.PXUSDHKD['rate']:.2f} 港元", "0.00")
inp("fxh", f"港元兌人民幣（1 人民幣折合港元；{FN.PXUSDHKD['date']} 收盤交叉）", "港元/人民幣", 1.14, sg("fxh")[1], 1.19, "Derived", sg("fxh")[4] + "；" + sg("fxh")[5], "目標價由人民幣換算港元：只影響港元表示。低／高＝約 ±2%（同騰訊樣板）", "0.0000")
inp("fxu", f"人民幣兌美元（1 美元折合人民幣；{FN.PXUSDCNY['date']} 收盤）", "人民幣/US$", 6.4, sg("fxu")[1], 7.0, "Verified", sg("fxu")[5], "換算美元股利與 Tokenomics 美元口徑；低／高 6.4／7.0 同騰訊樣板", "0.0000")
inp("sh_iss", "已發行股份（2026-11-30，港交所月報表；含股份獎勵預發股）", "百萬股", None, sg("sh_iss")[1], None, "Verified", sg("sh_iss")[5], "庫存股 0；10 月底 19,901.96", "#,##0.0")
inp("sh_val", "評價日股數（基準＝已發行股份；低＝配售後基本股數推估；高＝已發行＋可轉債攤薄推估）", "百萬股", round(SH_POST, 1), sg("sh_iss")[1], round(sg("sh_iss")[1] + DIL_Q2 - (sg("sh_iss")[1] - SH_POST), 1), "Derived",
    f"DCF 規格 v1.1.4 第 3a 節：取最接近完全攤薄的股數。月報表（2026-11-30）未行使購股權 {sg('opt_out')[1]:.3f}、未歸屬受限制股份單位 {sg('rsu_out')[1]:.3f} 百萬股；預發股是否已涵蓋未揭露，為避免重複計算不另加（全部另加的影響見 README 已知限制）。已發行股份含為股份獎勵預先發行、尚未歸屬的股份（約 0.55 十億股，高於加權基本股數的部分），故近於完全攤薄。FY27Q2 加權攤薄 19,777 只含配售約 1.5 個月，偏低，不用",
    f"低案＝FY27 上半年加權基本 x 2 − FY27Q2 加權基本 ＋ 配售 710＝{SH_POST:,.0f}（Derived，下界）；高案＝低案＋FY27Q2 攤薄差 {DIL_Q2}（Derived）", "#,##0")
inp("sh_out", "流通股數（股利與同業比較用，＝已發行股份，基本股數）", "百萬股", None, "=@sh_iss@", None, "Derived", "同上", "", "#,##0")
inp("cash_c", "現金及現金等價物（2026-09-30）", "百萬人民幣", None, sg("cash")[1], None, "Verified", sg("cash")[5], "受限現金 40,635 另列、排除（DCF 規格第 3a 節）", "#,##0")
inp("sti", "短期投資", "百萬人民幣", None, sg("sti")[1], None, "Verified", sg("sti")[5], "", "#,##0")
inp("liq", "現金及其他流動投資（公司定義，可自由動用）", "百萬人民幣", None, sg("liq")[1], None, "Interested-party", sg("liq")[5], "公司自訂口徑；含列於權益證券及其他投資的其他財務投資（定存、存單、債券）", "#,##0")
inp("treas", "其他財務投資（由公司定義推得＝現金及其他流動投資 − 現金 − 短期投資）", "百萬人民幣", None, "=@liq@-@cash_c@-@sti@", None, "Derived", "上列三項相減", "列在權益證券及其他投資內，從投資中扣出以免重複", "#,##0")
inp("eqsec", "權益證券及其他投資（流動＋非流動）", "百萬人民幣", None, sg("eqsec_c")[1] + sg("eqsec_nc")[1], None, "Verified", f"流動 {sg('eqsec_c')[1]:,}＋非流動 {sg('eqsec_nc')[1]:,}（{SQ2}）", "", "#,##0")
inp("inv_l", "股權投資（權益證券及其他投資扣除其他財務投資）", "百萬人民幣", None, "=170246+154667+11444", None, "Derived", "FY2027 期中報告附註 7（2026-09-30）：上市股權 170,246＋非上市股權 154,667＋債權投資 11,444", "同附註其他財務投資 133,973 中未受限的 129,973 已含在公司定義的流動投資、4,000 已質押，兩者都不計；上市股權以公允價值、非上市以計量替代法；未逐檔重估到現價日", "#,##0")
inp("hc_l", "股權投資估值係數（相對帳面；含處分稅負與大額股權折價）", "倍", 0.6, 0.8, 1.0, "Assumed", "無揭露；上市與非上市混合、處分稅負未揭露", "非營業權益投資計入（DCF 規格第 3a 節）；投資收益與權益法損益不進 FCFF", "0.00")
inp("inv_u", "權益法投資（含螞蟻集團 33%，帳面）", "百萬人民幣", None, sg("eqm_inv")[1], None, "Verified", sg("eqm_inv")[5], "螞蟻集團未上市；帳面非可變現價值", "#,##0")
inp("hc_u", "權益法投資估值係數（相對帳面）", "倍", 0.5, 1.0, 1.5, "Assumed", "螞蟻集團 FY27 上半年分紅 3,286 百萬人民幣、季度應佔利潤約 3.5 十億（Verified）；帳面與公允價值差距未揭露", "Sens 另列設 0 案", "0.00")
for k in ("cbb", "ncbb"):
    inp(k, sg(k)[0], "百萬人民幣", None, sg(k)[1], None, "Verified", sg(k)[5], "帳面值", "#,##0")
inp("notes", "無擔保優先票據（非流動；面額）", "百萬人民幣", None, f"={sg('notes_usd')[1]}*{sg('fxu_bs')[1]}+{sg('notes_rmb')[1]}", None, "Derived", sg("notes_usd")[5] + "；" + sg("fxu_bs")[5],
    f"面額 146.5 億美元 x {sg('fxu_bs')[1]}＋170 億人民幣；帳面值 {sg('notes_bv')[1]:,}。面額取 2026-03-31 的 20-F，之後發行或贖回未見揭露", "#,##0")
inp("conv", "可轉換無擔保優先票據（非流動；面額）", "百萬人民幣", None, f"={sg('conv_bv')[1]}+{sg('conv_disc')[1]}", None, "Derived", sg("conv_disc")[5] + " 附註 12", f"帳面值 {sg('conv_bv')[1]:,}＋未攤銷折價與發行成本 253＋223", "#,##0")
inp("exch", "可交換債券（非流動；面額）", "百萬人民幣", None, f"={sg('exch_hkd')[1]}*{sg('fxh_bs')[1]}", None, "Derived", sg("exch_hkd")[5] + " 附註 13", f"面額約 120 億港元（約數）x {sg('fxh_bs')[1]}；帳面值 {sg('exch_bv')[1]:,}（轉換權分拆後）", "#,##0")
inp("debt0", "有息債務合計（銀行借款＋優先票據＋可轉債＋可交換債）", "百萬人民幣", None, "=@cbb@+@ncbb@+@notes@+@conv@+@exch@", None, "Derived", "上列五項相加（票據、可轉債、可交換債用面額，DCF 規格第 3a 節）", f"帳面值口徑（公司『總債務』定義）{DEBT_BV:,}", "#,##0")
inp("nci_v", "非控制性權益＋夾層權益（帳面，2026-09-30）", "百萬人民幣", None, sg("nci")[1] + sg("mezz")[1], None, "Verified", f"非控制性權益 {sg('nci')[1]:,}＋夾層權益 {sg('mezz')[1]:,}（{SQ2}）", "只在 DCF 股權橋扣一次；P/S 主腿為市值口徑，v0.2 起不扣", "#,##0")

sec("B. 營收：FY2027E 下半年（最新季水準持平；分部頁 Seg）與 FY2028 起各分部成長")
inp("cmr_h1o", "FY2026 上半年 CMR（舊分部口徑）", "百萬人民幣", None, CMR_H1O, None, "Verified", FN.SRC["FY26Q2"], "新舊口徑 FY26Q2 CMR 78,855 對 78,927，差 0.1%", "#,##0")
inp("cmr_h2o", "FY2026 下半年 CMR（舊分部口徑，FY26Q3 102,664＋FY26Q4 73,024）", "百萬人民幣", None, CMR_H2O, None, "Verified", FN.SRC["FY26Q4"], "", "#,##0")
inp("h_cne", "中國電商 FY2027E 下半年相對上半年（＝FY2026 CMR 下半年 ÷ 上半年 − 1；含 11.11 季節性）", "%", 0.0, "=@cmr_h2o@/@cmr_h1o@-1", 0.09, "Derived", "舊口徑 CMR 季節性（上列兩列）；低／高＝0 與 2 倍", "", "0.0%")
inp("h_hold", "其餘分部 FY2027E 下半年相對『最新季 x 2』的調整", "%", -0.05, 0.0, 0.05, "Assumed", "規則：下半年＝FY27Q2 水準 x 2（不外推改善或惡化，同騰訊樣板的最新季持平）", "雲另以 h_cloud 調整", "0.0%")
inp("h_cloud", "AI 雲 FY2027E 下半年相對『FY27Q2 x 2』的成長", "%", 0.0, 0.10, 0.25, "Assumed", "FY27Q1→Q2 季增 25.9%（Seg 頁）；管理層稱明年雲收入成長目標 30%–45%（Interested-party）；基準取季增約 5% 兩季", "", "0.0%")
inp("cne28", "中國電商（淘天）年增：FY2028", "%", -0.03, 0.02, 0.05, "Assumed", "FY27 上半年年增 −6.8%（CMR −6%，其中補貼改列營收抵減；同口徑 +1%，Interested-party）", "", "0.0%")
inp("cne33", "中國電商年增：FY2033（FY2028 起線性）", "%", -0.01, 0.02, 0.04, "Assumed", "無證據；中國線上實物零售成長個位數", "", "0.0%")
inp("qc28", "中國即時零售年增：FY2028", "%", 0.05, 0.12, 0.20, "Assumed", "FY27Q2 年增 22%（盒馬帶動）；管理層稱維持市占、改善單位經濟（Interested-party）", "", "0.0%")
inp("qc33", "中國即時零售年增：FY2033", "%", 0.02, 0.06, 0.10, "Assumed", "無證據", "", "0.0%")
inp("intl28", "國際電商年增：FY2028", "%", -0.03, 0.05, 0.10, "Assumed", "FY27Q2 年減 8%（歐盟關稅改革影響 AliExpress；Trendyol 成長）", "", "0.0%")
inp("intl33", "國際電商年增：FY2033", "%", 0.02, 0.05, 0.08, "Assumed", "無證據", "", "0.0%")
inp("ws_g", "全球批發年增（FY2028 起）", "%", 0.02, 0.05, 0.08, "Assumed", "FY27Q2 年增 6%", "", "0.0%")
inp("oth_g", "所有其他年增（FY2028 起）", "%", -0.03, 0.02, 0.05, "Assumed", "FY27Q2 年減 5%（菜鳥減少；高德與阿里健康成長）", "", "0.0%")
inp("ail28", "AI 實驗室與應用營收年增：FY2028", "%", 0.30, 0.60, 1.00, "Assumed", "FY27Q2 年增 51%（代理型 AI 產品需求）", "", "0%")
inp("ail33", "AI 實驗室與應用營收年增：FY2033", "%", 0.10, 0.25, 0.40, "Assumed", "無證據", "", "0%")
inp("elim_pct", "分部間抵銷占分部營收合計（FY27 上半年）", "%", None, ELIM_PCT, None, "Derived", "Seg 頁 FY27 上半年；持平", "負值＝抵減", "0.00%")
inp("cg28_A", "情境 A：AI 雲營收年增 FY2028", "%", 0.38, 0.45, 0.55, "Assumed", "管理層稱明年雲收入成長目標 30%–45%、2028 曆年 50% 以上、2030 年對外雲收入 1,000 億美元（Interested-party）；A＝達到區間上緣", "", "0%")
inp("cg28_B", "情境 B：同上", "%", 0.28, 0.38, 0.45, "Assumed", "同上；基準＝區間中點", "", "0%")
inp("cg28_C", "情境 C：同上", "%", 0.15, 0.28, 0.38, "Assumed", "同上；C＝低於區間（出口管制下修 20 GW 目標、價格戰）", "", "0%")
inp("cg33_A", "情境 A：AI 雲營收年增 FY2033（FY2028 起線性）", "%", 0.12, 0.18, 0.24, "Assumed", "無證據；A＝FY2031 前後達成 2030 年對外雲收入目標", "", "0%")
inp("cg33_B", "情境 B：同上", "%", 0.06, 0.12, 0.18, "Assumed", "同上", "", "0%")
inp("cg33_C", "情境 C：同上", "%", 0.0, 0.06, 0.12, "Assumed", "同上", "", "0%")
inp("al28_A", "情境 A：AI 實驗室與應用 FY2028 經調整 EBITA 虧損", "百萬人民幣", 20000, 30000, 40000, "Assumed", "FY27 上半年虧損 24,364（Seg 頁）；A＝千問 App 與 QwenWork 變現、推論成本下降", "正值＝虧損", "#,##0")
inp("al28_B", "情境 B：同上", "百萬人民幣", 30000, 40000, 50000, "Assumed", "同上；基準＝略低於 FY2027E 年化", "", "#,##0")
inp("al28_C", "情境 C：同上", "百萬人民幣", 40000, 50000, 65000, "Assumed", "同上；C＝用量擴大、變現落後", "", "#,##0")
inp("al33_A", "情境 A：AI 實驗室與應用 FY2033 經調整 EBITA 虧損（FY2028 起線性；負＝獲利）", "百萬人民幣", -30000, -15000, 10000, "Assumed", "無證據", "", "#,##0")
inp("al33_B", "情境 B：同上", "百萬人民幣", -15000, 10000, 35000, "Assumed", "同上", "", "#,##0")
inp("al33_C", "情境 C：同上", "百萬人民幣", 10000, 35000, 60000, "Assumed", "同上", "", "#,##0")

sec("C. 利潤：電商集團利益率、雲端 EBITDA 利益率、其他分部")
inp("m_ecg2h", "電商集團 FY2027E 下半年經調整 EBITA 利益率（＝FY27Q2）", "%", M_ECG_Q2 - 0.03, "=Seg!F[e_ecg]/Seg!F[ecg]", M_ECG_Q2 + 0.02, "Derived", "FY27Q2 電商集團 EBITA 38,851 ÷ 營收 197,237（Seg 頁）", "FY27 上半年 19.5%", "0.0%")
inp("me28_A", "情境 A：電商集團經調整 EBITA 利益率 FY2028", "%", 0.21, 0.225, 0.24, "Assumed", "管理層稱即時零售明年虧損減半、FY2029 轉盈（Interested-party）；A＝如期且淘天變現回升", "", "0.0%")
inp("me28_B", "情境 B：同上", "%", 0.19, 0.21, 0.225, "Assumed", "同上；基準＝虧損收斂但慢於指引", "", "0.0%")
inp("me28_C", "情境 C：同上", "%", 0.17, 0.19, 0.21, "Assumed", "同上；C＝美團、京東補貼戰延續，持平於現水準", "", "0.0%")
inp("me33_A", "情境 A：電商集團經調整 EBITA 利益率 FY2033（FY2028 起線性）", "%", 0.225, 0.25, 0.28, "Assumed", "舊口徑 FY2025 中國電商集團 EBITA 利益率約 34%（即時零售擴張前；facts 未列，只作量級）", "", "0.0%")
inp("me33_B", "情境 B：同上", "%", 0.19, 0.225, 0.25, "Assumed", "同上", "", "0.0%")
inp("me33_C", "情境 C：同上", "%", 0.16, 0.19, 0.225, "Assumed", "同上", "", "0.0%")
inp("cl_sh", "雲端占集團資本支出與折舊比例", "%", 0.70, 0.80, 0.90, "Assumed", "公司稱資本支出主要用於雲端電腦設備與資料中心（Verified 文字）；比例未揭露（未找到）", "決定雲端折舊與雲端 EBITDA 利益率校準", "0%")
inp("mc33_A", "情境 A：AI 雲 EBITDA 利益率 FY2033（由 FY2027E 校準值線性）", "%", 0.36, 0.42, 0.48, "Assumed", "管理層 2030 年對外雲利潤率 20% 以上目標（Interested-party，口徑未說明）", "EBITDA＝EBITA＋雲端折舊", "0%")
inp("mc33_B", "情境 B：同上", "%", 0.30, 0.36, 0.42, "Assumed", "同上", "", "0%")
inp("mc33_C", "情境 C：同上", "%", 0.24, 0.30, 0.36, "Assumed", "同上；C＝價格戰、自研晶片效益延後", "", "0%")
inp("mo28", "所有其他經調整 EBITA 利益率：FY2028", "%", -0.12, -0.08, -0.04, "Assumed", f"FY27 上半年 {M_OTH_H1:.1%}（Seg 頁；科技業務投資增加）", "", "0.0%")
inp("mo33", "所有其他經調整 EBITA 利益率：FY2033", "%", -0.08, -0.03, 0.02, "Assumed", "無證據", "", "0.0%")
inp("ue_pct", "未分配＋分部間抵銷 EBITA 占營收（FY27 上半年）", "%", None, UE_PCT, None, "Derived", "Seg 頁；持平", "", "0.00%")
inp("sbc_pct", "非現金股份薪酬占營收（近四季；DCF 計為費用）", "%", None, SBC_PCT, None, "Derived", "近四季非現金股份薪酬 ÷ 營收（Q 頁）", "EBIT（DCF）＝經調整 EBITA − 非現金股份薪酬；低於 15%，G13 延伸期收斂不適用", "0.00%")
inp("amort_pct", "無形資產攤銷占營收（FY27 上半年）", "%", None, AMORT_PCT, None, "Derived", "Q 頁 FY27Q1＋Q2", "只進營業利益與 EPS；DCF 不扣（收購會計、非現金）", "0.00%")
inp("cogs_pct", "營業成本率（近四季）", "%", COGS_PCT - 0.03, f"=Q!N{Qr['cogs']}/Q!N{Qr['rev']}", COGS_PCT + 0.03, "Derived", "營業成本 ÷ 營收，近四季（Q 頁）", "只影響毛利與營業費用拆分，不影響營業利益", "0.0%")

sec("D. 資本支出與折舊（AI 基礎設施）；Tokenomics 單位成本口徑對照")
inp("capex_2h", "資本支出 FY2027E 下半年（購置物業及設備）", "百萬人民幣", 85000, 110000, 140000, "Assumed", "FY27Q1 67,660、FY27Q2 50,463（Q 頁）；管理層稱投資高峰在 2027 上半年至 2028 年（Interested-party）", "FY2027E＝上半年實績＋本列", "#,##0")
inp("cxi28", "雲端資本支出占雲營收：FY2028（高峰後路徑起點）", "%", 0.50, 0.60, 0.67, "Assumed", "公司指引：投資高峰在曆年 2027–2028 年（FY27Q2 電話會議，https://quartr.com/events/alibaba-group-holding-limited-baba-q2-2027_337hVsuz ）、自由現金流 2028 年下半年才整體轉正（https://www.tikr.com/blog/alibaba-is-down-44-this-year-wu-now-sees-positive-cash-flow-in-the-second-half-of-2028 ）；公司沒有給年度金額，基準 60% 使 FY2028E 資本支出約等於 FY2027E，不低於高峰年", "v0.2 由 48% 改為 60%：48% 是由自設的 200,000 回推，會讓 FY2028 資本支出比 FY2027 少約兩成，和公司指引相反。低 50%＝轉述稱整體資本支出可能稍降；高 67%＝原區間上緣。FY2027E 約 75%（PL 頁）", "0%")
inp("cxi33", "雲端資本支出占雲營收：FY2033（FY2028 起線性）", "%", 0.25, 0.35, 0.45, "Assumed", "無證據；成熟雲端大廠資本支出約占雲營收 30%–50%（Analogy，未逐家量測）", "", "0%")
inp("cx_mode", "高峰後雲端資本支出的算法（0＝雲營收 x 資本密集度，金額隨營收上升；1＝FY2029 高峰後金額依 cx_chg 變動）", "0／1", None, 0, 1, "Assumed", "公司說投資高峰在曆年 2027–2028 年、自由現金流 2028 年下半年轉正（Interested-party，FY27Q2 電話會議）；基準的金額到 FY2032 仍在增加，比公司說法保守", "高案＝FY2029 後金額持平（cx_chg＝0）；另有「每年降 10%、連兩年後持平」的組合案。兩案都沒有同步下修雲營收，因此是偏樂觀的讀法", "0")
inp("cx_chg", "高峰後雲端資本支出金額的年變動（FY2030、FY2031 兩年，之後持平；cx_mode＝1 時才作用）", "%", None, 0, None, "Assumed", "沒有公司數據；只供敏感度組合案使用", "", "0%")
inp("ncx_pct", "非雲端資本支出占非雲端營收（FY2028 起）", "%", 0.015, 0.025, 0.035, "Assumed", "FY2026 資本支出 122,021 x (1 − 雲端占比) ÷ 非雲端營收約 2.8%（推得）", "", "0.0%")
inp("da_g2h", "FY2027E 下半年折舊相對『FY27Q2 x 2』的成長", "%", 0.05, 0.10, 0.20, "Assumed", "折舊 FY27Q1 11,814、FY27Q2 13,419（季增 13.6%；Q 頁）", "", "0%")
inp("dep_sl", "折舊滾動法（0＝餘額遞減滾動；1＝直線，每年資本支出自次年起按年限平均攤提）", "0／1", None, 0, 1, "Assumed", "計算方式；PL 頁雲端折舊與非雲端折舊", "已知限制：0 的寫法五年後仍有約三分之一沒攤完，後段折舊偏低。FY2033 雲端 EBITDA 利益率是配合這個折舊訂的，只改折舊會讓雲端 EBITA 利益率由約 12% 掉到約 6%，低於最近一季 14.5% 與公司目標 20% 以上，所以兩者要一起改；Sens 列出只改折舊與一起改兩案", "0")
inp("life", "雲端資產折舊年限（伺服器、GPU）", "年", 4, 5, 6, "Assumed", "公司未揭露（未找到）；折舊隨前期資本支出滾動", "", "0")
inp("life_nc", "非雲端資產折舊年限（物流、門店、辦公）", "年", 7, 10, 15, "Assumed", "無證據", "", "0")
inp("tk_cx", f"Tokenomics 每 GW 資本支出（IF_CapexTotal，{_G} 基準）", "US$B/GW", None, tk_cx["基準"], None, "Analogy", f"Tokenomics {TKV}（{SNAPSRC}）", "美國 GPU 架構口徑；阿里雲含自研晶片與國產 GPU，單位成本不同（類比）", "0.00")
inp("tk_hold", f"Tokenomics 年持有成本 ÷ 資本支出（IF_HoldEcon÷IF_CapexTotal，{_G}；低＝低成本、高＝高成本欄）", "比例", tk_hold["低成本"], tk_hold["基準"], tk_hold["高成本"], "Analogy",
    f"Tokenomics {TKV}：IF_HoldEcon {tk_he['基準']:.3f} ÷ IF_CapexTotal {tk_cx['基準']:.3f}（{SNAPSRC}）", "IF_HoldEcon｜每投入 1 元資本支出，每年需多少收入才能回收資本（WACC 10%）與營運成本；只用於回本比對照", "0.000")
inp("tk_turn", "Tokenomics 2025 每上線 GW 營收 ÷ 每 GW 資本支出（L1_RevPerGW25 ÷ IF_CapexTotal）", "比例", None, tk_turn, None, "Analogy", f"Tokenomics {TKV}：L1_RevPerGW25 {tk_rev:.3f} ÷ {tk_cx['基準']:.3f}", "全球 AI 算力 2025 年的實際收入周轉；只作對照，不進模型", "0.000")

sec("E. 損益與現金流（比率參數基準＝持平於最近實績；G2 第 3 條）")
inp("y_cash", "現金及其他流動投資收益率（EPS 與收支關卡用）", "%", 0.01, 0.02, 0.03, "Assumed", "利息收入未單列（與投資損益合併揭露）；中國 10 年期國債約 1.6%", "進 EPS 與收支關卡的利息收入，不進 FCFF", "0.0%")
inp("intexp_ttm", "利息費用（近四季）", "百萬人民幣", None, f"=-Q!N{Qr['intexp']}", None, "Derived", "Q 頁近四季", "", "#,##0")
inp("eqm_ttm", "權益法投資損益（近四季）", "百萬人民幣", None, f"=Q!N{Qr['eqm']}", None, "Derived", "Q 頁近四季（含減值）", "", "#,##0")
inp("fin_net", "營業外淨額（年；現金收益＋權益法損益 − 利息費用；不預測投資市值變動）", "百萬人民幣", None, "=@y_cash@*@liq@+@eqm_ttm@-@intexp_ttm@", None, "Derived", "上列三項", "只進損益與 EPS，不進 FCFF（DCF 只用 EBIT）", "#,##0")
inp("tax", "稅率（FY2026 有效稅率）", "%", 0.18, TAX26, 0.27, "Derived", "FY2026 所得稅 30,045 ÷ 稅前利益 129,387（Hist 頁）；FY2025 22.8%；近四季含投資市值利得的遞延稅，不用", "中國法定 25%、高新技術企業 15%", "0.0%")
inp("wc_k", "營運資金增加占營收增量", "%", -0.03, 0.0, 0.03, "Assumed", "平台與雲端預收款通常為負營運資金；公司稱雲端客戶預付款增加（Interested-party）", "", "0%")
inp("dps_usd", "每股股利（FY2026 年度常規股利，美元）", "美元", None, sg("dps")[1], None, "Verified", sg("dps")[5], "DCF 規格第 3a 節 dps_tgt：最近一次已發放年度股利（FY2025 另含一次性特別股利，不外推）", "0.00000")
inp("dps0", "每股股利（港元）＝美元股利 x 人民幣兌美元 x 港元兌人民幣", "港元", None, "=@dps_usd@*@fxu@*@fxh@", None, "Derived", "上列換算", "", "0.000")
inp("dps_g", "每股股利年增", "%", 0.0, 0.05, 0.10, "Assumed", "無揭露政策；FY2025、FY2026 常規股利同為每股 0.13125 美元", "", "0%")
inp("nci_pl", "非控制性權益占淨利比（EPS 用）", "%", -0.02, 0.0, 0.02, "Assumed", "FY2026 非控制性權益分攤虧損 1,465（占淨利 −1.4%）；FY27 上半年 −0.4%（Q 頁）", "只影響 EPS", "0.0%")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（中國 10 年期國債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）；Trading Economics 非官方收盤、單一來源；現金流為人民幣，故用 CN（G11 第 5 條）", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）")
inp("beta", "β（港股同業快手、騰訊 Blume β 的中位數；資料商對美國大盤的阿里 ADS β 0.43 不用）", "倍", 0.8, "=(0.67*1.27+0.33+0.67*0.75+0.33)/2", 1.3, "Analogy", "software_ai/kuaishou/data/inputs/in.csv beta 列（StockAnalysis 1.27，Blume 1.18）；software_ai/tencent/data/inputs/in.csv beta 列（StockAnalysis 0.75，Blume 0.83）；兩家中位數＝平均（沿用 2026-12-19 專案預設，美團同法）；資料商 ADS β " + str(sg("beta_ss")[1]) + "（" + sg("beta_ss")[5] + "）只作對照", "資料商 β 0.43 明顯低於港股同業，視為離群；對恒生指數迴歸的阿里 β 未找到", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.005, 0.01, 0.02, "Assumed", "公司為投資級發行人；票據殖利率未逐檔查證（未找到）", "", "0.0%")
inp("g_tv", "永續成長率（人民幣名目）", "%", 0.015, 0.02, 0.025, "Assumed", "沿用 2026-12-19 專案預設（美團同法）：人民幣名目永續成長不宜高於人民幣長期無風險利率（中國 10 年期約 1.6%）太多，基準 2.0%、區間 1.5%–2.5%；RONIC＝WACC 時 g 只經 (1+g) 影響", "", "0.0%")
PSG_MED = RMG["psg_stats"]["median"]
PEER_G = RMG["growth_ratio"]["peer_median_g"]
PS_LO, PS_HI = RMG["sens"]["ps_low"], RMG["sens"]["ps_high"]
inp("lfl_q3", "同口徑營收年增 FY26Q3（剔除高鑫零售與銀泰）", "%", None, 0.09, None, "Interested-party", FN.SRC["FY26Q3"] + "（公司業績公告：同口徑年增 9%，帳面 2%）", "公司自算的非 GAAP 口徑，四捨五入到整數", "0%")
inp("lfl_q4", "同口徑營收年增 FY26Q4（剔除高鑫零售與銀泰）", "%", None, 0.11, None, "Interested-party", FN.SRC["FY26Q4"] + "（公司業績公告：同口徑年增 11%，帳面 3%）", "同上", "0%")
inp("g_lfl", "本公司同口徑近四季營收年增", "%", None, f"=Q!N{Qr['rev']}/(Q!H{Qr['rev']}/(1+@lfl_q3@)+Q!I{Qr['rev']}/(1+@lfl_q4@)+Q!F{Qr['rev']}+Q!G{Qr['rev']})-1", None, "Derived", "近四季營收 ÷ 去年同期同口徑營收 − 1；兩家子公司在 2025 年 3 月底以前處分，FY27Q1、Q2 的比較基期已不含它們", "規格第 5 節第 4 條：處分要剔除。帳面年增約 5.6%", "0.0%")
inp("peer_g", "同業近四季營收年增中位", "%", None, PEER_G, None, "Derived", "software_ai/data/relmult_hist/out/alibaba.json growth_ratio.peer_median_g（" + "、".join(RMG["growth_ratio"]["peers_used"]) + "）", "", "0.0%")
_iv = {x[0]: x[4] for x in IN_ROWS if x[0] != "#"}
_rv = dict(zip(FN.QS, FN.QDATA["rev"]))
LFL_G = sum(_rv[q] for q in ("FY26Q3", "FY26Q4", "FY27Q1", "FY27Q2")) / (_rv["FY26Q3"] / (1 + _iv["lfl_q3"]) + _rv["FY26Q4"] / (1 + _iv["lfl_q4"]) + _rv["FY26Q1"] + _rv["FY26Q2"]) - 1
GEO_LFL = (RMG["ps_reading"] * PSG_MED * LFL_G / PEER_G) ** 0.5   # 未夾
REL_B = min(PS_HI, max(PS_LO, GEO_LFL))
REL_LO = max(PS_LO, (PS_LO * RMG["sens"]["psg_low"] * LFL_G / RMG["growth_ratio"]["company_g"]) ** 0.5)
inp("rel_adj", "同業倍數相對調整：相對倍數（本公司 ÷ 同業；PS 與 PSG 兩讀數幾何平均，夾在近 20 季範圍）", "倍", REL_LO, f"=MIN({PS_HI!r},MAX({PS_LO!r},SQRT({RMG['ps_reading']!r}*{PSG_MED!r}*@g_lfl@/@peer_g@)))", None, "Derived",
    "software_ai/data/relmult_hist/out/alibaba.json 的 ps_reading、psg_stats.median、ps_stats；規格 docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 3、4 條", f"成長比改用同口徑成長後，未夾讀數約 {GEO_LFL:.2f}，超過自身近 20 季最高 {PS_HI:.2f}，取最高值。歷史 PSG 中位仍是帳面口徑，沒有重算。Sens 另列未夾、帳面成長、只用 PS、相對倍數＝1", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（高案：資料庫最近一季中位）", "倍", None, _pb, _dbm, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；高案改取資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；預設、可撤回", "三情境企業價值皆為正時不影響數值", "0")
inp("comp_nci", "同業比較是否扣非控制權益（0＝不扣；1＝舊版做法）", "0／1", None, 0, 1, "Derived", "市值 ÷ 營收得到的是母公司股東的市值，同業市值本來就不含少數股權，再扣一次會重複", "v0.2 新增；DCF 股權橋照常扣除", "0")
inp("gate_old", "收支關卡口徑（0＝只計評價日之後，並計現金利息收入；1＝舊版：FY2027 計全年、不計利息收入）", "0／1", None, 0, 1, "Derived", "FY2027 上半年的支出已經反映在 2026-09-30 的現金與債務，再計一次會重複", "v0.2 新增；舊口徑保留為對照", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("cl_ext_sh", "AI 雲對外收入占比（FY27Q2；對外 ÷（對外＋對內））", "比例", None, f"={sg('cl_ext_q2')[1]}/({sg('cl_ext_q2')[1]}+{sg('cl_int_q2')[1]})", None, "Derived", sg("cl_ext_q2")[5] + "：對外 47、對內 14 十億（十億元捨入）", "只用於 Recon 頁對照公司 2030 年對外雲收入目標，不進模型", "0.0%")
inp("cl_tgt", "管理層 2030 年對外雲收入目標（十億美元）", "十億美元", None, sg("cl_tgt30")[1], None, "Interested-party", sg("cl_tgt30")[5] + "：" + sg("cl_tgt30")[4], "來源誘因：管理層目標；只作對照，不進模型", "0")
inp("cons_tp", "市場共識目標價（每股港元＝每 ADS 美元 ÷ 8 x 美元兌港元）", "港元", None, round(sg("cons_tp")[1] / 8 * FN.PXUSDHKD["rate"], 2), None, "Interested-party", sg("cons_tp")[5] + "：" + sg("cons_tp")[4], "來源誘因：賣方預估；只作對照，不進模型", "0.00")
inp("cons_rev27", "市場共識 FY2027 營收", "百萬人民幣", None, sg("cons_rev27")[1], None, "Interested-party", sg("cons_rev27")[5], "來源誘因：賣方預估；只作對照，不進模型", "#,##0")
inp("cons_eps27", "市場共識 FY2027 EPS（每股人民幣＝每 ADS ÷ 8；非 GAAP）", "人民幣", None, round(sg("cons_eps27")[1] / 8, 3), None, "Interested-party", sg("cons_eps27")[5], "來源誘因：賣方預估；口徑非 GAAP；只作對照，不進模型", "0.00")

NAMES_SCN = {"cg28_A", "cg28_B", "cg28_C", "cg33_A", "cg33_B", "cg33_C", "al28_A", "al28_B", "al28_C", "al33_A", "al33_B", "al33_C",
             "me28_A", "me28_B", "me28_C", "me33_A", "me33_B", "me33_C", "mc33_A", "mc33_B", "mc33_C", "tpw_A", "tpw_B", "tpw_C"}
SENS_SKIP = set()
SENS_NOMODEL = {"cons_tp", "cons_rev27", "cons_eps27", "tk_turn", "cl_ext_sh", "cl_tgt"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", f"事實來源：facts_alibaba.py（寫出 data/facts_alibaba.csv）、data/research_alibaba.md；Tokenomics 只讀 data/{SNAPF}（{TKV}）。金額百萬人民幣（US GAAP），每股值先以人民幣算、再轉港元；會計年度結束於 3 月 31 日，FY2027＝2026-04～2027-03。", None)
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因／說明"]):
    put(IN, f"{L(j+1)}3", h, BOLD, HDR)
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        r += 1
        continue
    INR[row[0]] = r
    r += 1

# Seg 頁列號（In 頁公式要用）
SEGK = ["cmr", "dsl", "cne", "qc", "intl", "ws", "ecg", "cloud", "ail", "oth", "unal", "elim", "srev", "e_ecg", "e_cloud", "e_ail", "e_oth", "e_unal", "e_elim", "e_tot"]
SGR = {k: 4 + i for i, k in enumerate(SEGK)}


def rsub(v):
    if not isinstance(v, str): return v
    v = re.sub(r"Seg!F\[(\w+)\]", lambda m: f"Seg!F{SGR[m.group(1)]}", v)
    return re.sub(r"@(\w+)@", lambda m: f"E{INR[m.group(1)]}", v)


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
for k, lab, unit, kA, kB, kC, fm in (("scn_cg28", "AI 雲營收年增 FY2028", "%", "cg28_A", "cg28_B", "cg28_C", "0%"),
                                      ("scn_cg33", "AI 雲營收年增 FY2033", "%", "cg33_A", "cg33_B", "cg33_C", "0%"),
                                      ("scn_mc33", "AI 雲 EBITDA 利益率 FY2033", "%", "mc33_A", "mc33_B", "mc33_C", "0%"),
                                      ("scn_al28", "AI 實驗室與應用 EBITA 虧損 FY2028（百萬人民幣）", "百萬人民幣", "al28_A", "al28_B", "al28_C", "#,##0"),
                                      ("scn_al33", "AI 實驗室與應用 EBITA 虧損 FY2033（百萬人民幣；負＝獲利）", "百萬人民幣", "al33_A", "al33_B", "al33_C", "#,##0"),
                                      ("scn_me28", "電商集團 EBITA 利益率 FY2028", "%", "me28_A", "me28_B", "me28_C", "0.0%"),
                                      ("scn_me33", "電商集團 EBITA 利益率 FY2033", "%", "me33_A", "me33_B", "me33_C", "0.0%"),
                                      ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在 AI 雲（成長、利益率）、AI 實驗室虧損與電商集團利益率（即時零售補貼戰）分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14; IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁：合併季度
# =====================================================================================
Q = S["Q"]
put(Q, "A1", "Q — 歷史事實（阿里巴巴業績公告，SEC 6-K 附件 99.1；逐列來源。百萬人民幣，US GAAP）", BOLD)
put(Q, "A2", "季別＝會計年度季（FY25Q3＝2024-12 季 … FY27Q2＝2026-09 季）。L＝FY2026（FY26Q1–Q4）、M＝FY27 上半年實績、N＝近四季（FY26Q3–FY27Q2）、O＝FY27 下半年預測（Seg 頁與 In 頁）、P＝FY2027E（M＋O）。"
         "折舊＝經調整 EBITDA − 經調整 EBITA（公司調節表）；EBIT（DCF）＝經調整 EBITA − 非現金股份薪酬（Derived）。全文逐列見 data/facts_alibaba.csv。", None)
QH = ["鍵", "指標", "單位"] + [f"{q}（{e}）" for q, e in zip(FN.QS, FN.QEND)] + ["FY2026", "FY27 上半年", "近四季", "FY27 下半年E", "FY2027E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}   # D..K
cD, cE, cF, cG, cH, cI, cJ, cK = (L(4 + i) for i in range(8))
QLAB2 = {"ebitda": "經調整 EBITDA（＝經調整 EBITA＋折舊；Derived）", "ebit_x": "EBIT（DCF 用＝經調整 EBITA − 非現金股份薪酬；Derived）"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k)); put(Q, f"C{rr}", "百萬人民幣")
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            put(Q, f"{QC[q]}{rr}", v, BLUE, None, "#,##0")
    elif k == "ebitda":
        for q in FN.QS:
            put(Q, f"{QC[q]}{rr}", f"={QC[q]}{QROW['ebita']}+{QC[q]}{QROW['dep']}", None, None, "#,##0")
    elif k == "ebit_x":
        for q in FN.QS:
            put(Q, f"{QC[q]}{rr}", f"={QC[q]}{QROW['ebita']}-{QC[q]}{QROW['sbc']}", None, None, "#,##0")
    put(Q, f"L{rr}", f"=SUM({cF}{rr}:{cI}{rr})", None, None, "#,##0")
    put(Q, f"M{rr}", f"=SUM({cJ}{rr}:{cK}{rr})", None, None, "#,##0")
    put(Q, f"N{rr}", f"=SUM({cH}{rr}:{cK}{rr})", None, None, "#,##0")
    put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0")
    tag = "Derived" if k in ("ebitda", "ebit_x") else ("Interested-party" if k in ("ebita", "fcf") else "Verified")
    put(Q, f"Q{rr}", tag)
    put(Q, f"R{rr}", "由上列 Derived" if tag == "Derived" else FN.SRC_Q["FY27Q2"] + "（各季取該季業績公告三個月欄；網址見 facts_alibaba.csv）")
    if tag == "Interested-party": put(Q, f"S{rr}", "公司非 GAAP 口徑；有呈現較佳獲利的誘因")
O_ = lambda k: f"O{QROW[k]}"
QSR = QROW["fcf"] + 3
put(Q, f"A{QSR}", "單點事實（facts_alibaba.py 的 SINGLE；數值＝D 欄）", BOLD)
for j, h in enumerate(["鍵", "指標", "單位", "數值", "期間／日期", "口徑", "標記", "出處", "來源誘因"]):
    put(Q, f"{L(j+1)}{QSR+1}", h, BOLD, HDR)
rr = QSR + 2
for k, (m, v, u, p, b, s_, t, inc) in FN.SINGLE.items():
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", m); put(Q, f"C{rr}", u); put(Q, f"D{rr}", v, BLUE); put(Q, f"E{rr}", p); put(Q, f"F{rr}", b); put(Q, f"G{rr}", t); put(Q, f"H{rr}", s_); put(Q, f"I{rr}", inc)
    rr += 1
put(Q, f"A{rr+1}", "未找到清單（不估計）", BOLD)
for i_, nf in enumerate(FN.NOTFOUND):
    put(Q, f"A{rr+2+i_}", f"未找到：{nf}")
Q.column_dimensions["B"].width = 50

# =====================================================================================
# Seg 頁：新分部（FY27Q1 起；公告重編前一年同季）與 FY2027E 下半年
# =====================================================================================
SE_ = S["Seg"]
put(SE_, "A1", "Seg — 報告分部（FY27Q1 起新口徑：電商集團、AI 雲與算力服務、AI 實驗室與應用、所有其他；百萬人民幣）。C–F＝四季實績（公告重編前一年同季），G＝FY26 上半年、H＝FY27 上半年、I＝上半年年增、J＝FY27 下半年預測、K＝FY2027E", BOLD)
put(SE_, "A2", "FY27 下半年預測規則：中國電商＝上半年 x (1＋h_cne，FY2026 舊口徑 CMR 下半年÷上半年)；AI 雲＝FY27Q2 x 2 x (1＋h_cloud)；其餘分部＝FY27Q2 x 2 x (1＋h_hold)（最新季水準持平）；分部間抵銷＝抵銷率 x 分部合計。"
             "EBITA：電商集團＝營收 x FY27Q2 利益率；AI 雲＝營收 x FY27Q2 利益率；AI 實驗室、未分配與抵銷＝FY27Q2 x 2；所有其他＝營收 x FY27 上半年利益率。舊口徑 FY2026 第三、四季沒有新口徑重編（未找到），故 FY2026 年度分部不列。")
for j, h in enumerate(["鍵", "項目", "FY26Q1（2025-06）", "FY26Q2（2025-09）", "FY27Q1（2026-06）", "FY27Q2（2026-09）", "FY26 上半年", "FY27 上半年", "上半年年增", "FY27 下半年E", "FY2027E", "標記", "來源"]):
    put(SE_, f"{L(j+1)}3", h, BOLD, HDR)
SEGLAB2 = dict(FN.SEGLAB, e_tot="經調整 EBITA 合計（核對＝Q 頁）")
for k in SEGK:
    rr = SGR[k]
    put(SE_, f"A{rr}", k); put(SE_, f"B{rr}", SEGLAB2[k])
    if k in FN.SEG:
        for j, v in enumerate(FN.SEG[k]):
            put(SE_, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0")
        put(SE_, f"L{rr}", "Verified"); put(SE_, f"M{rr}", FN.SRC["FY27Q2"] + "；" + FN.SRC["FY27Q1"])
    else:
        for c in "CDEF":
            put(SE_, f"{c}{rr}", "=" + "+".join(f"{c}{SGR[x]}" for x in ("e_ecg", "e_cloud", "e_ail", "e_oth", "e_unal", "e_elim")), None, None, "#,##0")
        put(SE_, f"L{rr}", "Derived")
    put(SE_, f"G{rr}", f"=C{rr}+D{rr}", None, None, "#,##0"); put(SE_, f"H{rr}", f"=E{rr}+F{rr}", None, None, "#,##0")
    put(SE_, f"I{rr}", f'=IF(G{rr}<=0,"N/M",H{rr}/G{rr}-1)', None, None, "0.0%")
    put(SE_, f"K{rr}", f"=H{rr}+J{rr}", None, None, "#,##0")
J_ = lambda k: f"J{SGR[k]}"
F_ = lambda k: f"F{SGR[k]}"
for k in ("cmr", "dsl"):
    put(SE_, J_(k), f"=H{SGR[k]}*(1+{I('h_cne')})", None, None, "#,##0")
put(SE_, J_("cne"), f"={J_('cmr')}+{J_('dsl')}", None, None, "#,##0")
for k in ("qc", "intl", "ws", "ail", "oth", "unal"):
    put(SE_, J_(k), f"={F_(k)}*2*(1+{I('h_hold')})", None, None, "#,##0")
put(SE_, J_("cloud"), f"={F_('cloud')}*2*(1+{I('h_cloud')})", None, None, "#,##0")
put(SE_, J_("ecg"), f"={J_('cne')}+{J_('qc')}+{J_('intl')}+{J_('ws')}", None, None, "#,##0")
put(SE_, J_("elim"), f"={I('elim_pct')}*({J_('ecg')}+{J_('cloud')}+{J_('ail')}+{J_('oth')})", None, None, "#,##0")
put(SE_, J_("srev"), f"={J_('ecg')}+{J_('cloud')}+{J_('ail')}+{J_('oth')}+{J_('unal')}+{J_('elim')}", None, None, "#,##0")
put(SE_, J_("e_ecg"), f"={J_('ecg')}*{I('m_ecg2h')}", None, None, "#,##0")
put(SE_, J_("e_cloud"), f"={J_('cloud')}*{F_('e_cloud')}/{F_('cloud')}", None, None, "#,##0")
put(SE_, J_("e_ail"), f"={F_('e_ail')}*2", None, None, "#,##0")
put(SE_, J_("e_oth"), f"={J_('oth')}*H{SGR['e_oth']}/H{SGR['oth']}", None, None, "#,##0")
put(SE_, J_("e_unal"), f"={F_('e_unal')}*2", None, None, "#,##0")
put(SE_, J_("e_elim"), f"={F_('e_elim')}*2", None, None, "#,##0")
put(SE_, J_("e_tot"), "=" + "+".join(J_(x) for x in ("e_ecg", "e_cloud", "e_ail", "e_oth", "e_unal", "e_elim")), None, None, "#,##0")
rr = SGR["e_tot"] + 2
SEGCHK = rr
put(SE_, f"A{rr}", "檢查：分部營收合計 − 合併營收（C–F 與 J 欄）")
for c in "CDEFJ":
    put(SE_, f"{c}{rr}", f"={c}{SGR['ecg']}+{c}{SGR['cloud']}+{c}{SGR['ail']}+{c}{SGR['oth']}+{c}{SGR['unal']}+{c}{SGR['elim']}-{c}{SGR['srev']}", None, None, "0.0")
rr += 1
put(SE_, f"A{rr}", "檢查：電商集團子線合計 − 電商集團；中國電商子線 − 中國電商（C–F、J 欄，兩項絕對值和）")
for c in "CDEFJ":
    put(SE_, f"{c}{rr}", f"=ABS({c}{SGR['cne']}+{c}{SGR['qc']}+{c}{SGR['intl']}+{c}{SGR['ws']}-{c}{SGR['ecg']})+ABS({c}{SGR['cmr']}+{c}{SGR['dsl']}-{c}{SGR['cne']})", None, None, "0.0")
rr += 1
put(SE_, f"A{rr}", "檢查：分部 EBITA 合計 − Q 頁經調整 EBITA（FY26Q1、FY26Q2、FY27Q1、FY27Q2）")
for c, qc in zip("CDEF", (cF, cG, cJ, cK)):
    put(SE_, f"{c}{rr}", f"={c}{SGR['e_tot']}-Q!{qc}{QROW['ebita']}", None, None, "0.0")
SEG_EB_CHK = rr
SE_.column_dimensions["B"].width = 50
# Q 頁下半年預測（O 欄）
put(Q, O_("rev"), f"=Seg!J{SGR['srev']}", None, None, "#,##0")
put(Q, O_("ebita"), f"=Seg!J{SGR['e_tot']}", None, None, "#,##0")
put(Q, O_("dep"), f"={cK}{QROW['dep']}*2*(1+{I('da_g2h')})", None, None, "#,##0")
put(Q, O_("ebitda"), f"={O_('ebita')}+{O_('dep')}", None, None, "#,##0")
put(Q, O_("sbc"), f"={I('sbc_pct')}*{O_('rev')}", None, None, "#,##0")
put(Q, O_("ebit_x"), f"={O_('ebita')}-{O_('sbc')}", None, None, "#,##0")
put(Q, O_("amort"), f"={I('amort_pct')}*{O_('rev')}", None, None, "#,##0")
put(Q, O_("oi"), f"={O_('ebit_x')}-{O_('amort')}", None, None, "#,##0")
put(Q, O_("cogs"), f"={I('cogs_pct')}*{O_('rev')}", None, None, "#,##0")
put(Q, O_("pbt"), f"={O_('oi')}+{I('fin_net')}/2", None, None, "#,##0")
put(Q, O_("tax"), f"=MAX(0,{O_('pbt')})*{I('tax')}", None, None, "#,##0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "#,##0")
put(Q, O_("capex"), f"={I('capex_2h')}", None, None, "#,##0")
for k in ("pd", "sm", "ga", "gwimp", "ogain", "invinc", "intexp", "othinc", "eqm", "ni_att", "ocf", "fcf"):
    Q[f"O{QROW[k]}"].value = None; Q[f"P{QROW[k]}"].value = None

# =====================================================================================
# Hist 頁：年度歷史（FY2024–FY2026）
# =====================================================================================
HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2024–FY2026；會計年度結束於 3 月 31 日；百萬人民幣，US GAAP）。取自 FY2025、FY2026 年度業績公告。分部營收因 FY27Q1 改分部口徑、未重編年度，本頁只列合併數；舊口徑分部見 facts_alibaba.csv 未收（見 README 限制）", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬人民幣")
    for j, v in enumerate(vals):
        put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0")
    put(HS, f"F{rr}", "Interested-party" if k in ("y_ebita", "y_ebitda", "y_fcf") else "Verified"); put(HS, f"G{rr}", "阿里巴巴 FY2025、FY2026 年度業績公告（SEC 6-K 附件 99.1）")
    if k in ("y_ebita", "y_ebitda", "y_fcf"): put(HS, f"H{rr}", "公司非 GAAP 口徑")
    rr += 1
put(HS, "H3", "來源誘因", BOLD, HDR)
HR_["y_ebit"] = rr
put(HS, f"A{rr}", "EBIT（DCF 用＝經調整 EBITA − 非現金股份薪酬；Derived）"); put(HS, f"B{rr}", "百萬人民幣")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_ebita']}-{c}{HR_['y_sbc']}", None, None, "#,##0")
put(HS, f"F{rr}", "Derived")
rr += 1
put(HS, f"A{rr}", "檢查：營收 − 成本與費用 ＋ 其他利得 − 營業利益（FY2024–FY2026）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_rev']}-{c}{HR_['y_cogs']}-{c}{HR_['y_pd']}-{c}{HR_['y_sm']}-{c}{HR_['y_ga']}-{c}{HR_['y_amort']}-{c}{HR_['y_gwimp']}+{c}{HR_['y_ogain']}-{c}{HR_['y_oi']}", None, None, "0.0")
HCHK1 = rr
rr += 1
put(HS, f"A{rr}", "檢查：FY2026 合併營收 − Q 頁四季加總")
put(HS, f"E{rr}", f"=E{HR_['y_rev']}-Q!L{QROW['rev']}", None, None, "0.0")
HCHK2 = rr
HS.column_dimensions["A"].width = 56

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（百萬人民幣；三情境 A／B／C；FY2024A–FY2026A 合併實績，FY2027E＝上半年實績＋下半年預測，FY2028E–FY2033E 預測）", BOLD)
put(PL, "A2", "命題模組：AI 雲營收＝前一年 x (1＋情境成長率)；雲端 EBITA＝雲營收 x 雲端 EBITDA 利益率 − 雲端折舊；雲端折舊隨雲端資本支出滾動（年限 life），雲端資本支出 FY2027E＝上半年實績＋下半年絕對值（x 雲端占比）、FY2028 起＝雲營收 x 資本密集度（FY2028 起點 cxi28 線性降到 FY2033 cxi33；比例只降不升，金額仍隨雲營收增加）；資本支出採自由現金流口徑，不含辦公園區（FY2026 約 4,042）。"
             "因果：資本支出↑→折舊↑→雲端 EBITA↓，除非雲營收成長足夠；回本比＝雲營收 ÷（近 5 年雲端資本支出 x Tokenomics 年持有成本率，Analogy）。電商集團 EBITA＝營收 x 情境利益率（即時零售補貼戰與虧損收斂）。"
             "AI 實驗室與應用 EBITA＝情境虧損路徑。經調整 EBITA 合計 − 非現金股份薪酬＝EBIT（DCF）；再扣無形資產攤銷＝營業利益（不預測商譽減值與投資市值變動）。", None)
HRW = 4
put(PL, f"A{HRW}", "項目", BOLD, HDR); put(PL, f"B{HRW}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HRW}", y, BOLD, HDR)
TR, CR = 5, 6
put(PL, f"A{TR}", "年度序號 t（FY2027＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{CR}", "收斂比例（FY2028＝0，FY2033＝1）"); put(PL, f"B{CR}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 3)
    put(PL, f"{CL[j]}{CR}", f"=MAX(0,{CL[j]}{TR}-1)/5", None, None, "0.000")


def path(a, b, col, row=CR):
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${row})"


BLOCK = ["cne", "qc", "intl", "ws", "ecg", "cloud", "ail", "oth", "unal", "elim", "rev", "chk_seg", "chk_sub",
         "m_ecg", "e_ecg", "m_cl", "e_cloud", "e_ail", "e_oth", "e_ue", "ebita", "sbc", "ebit", "amort", "oi", "om",
         "capex", "cx_cl", "cx_nc", "dep_cl", "dep_nc", "da", "ebitda", "cl_ebitda", "cl_turn", "cl_pay", "ai_net",
         "cogs", "gp", "opx", "nonop", "pbt", "tax", "ni", "nia", "eps"]
LABEL = {"cne": ("中國電商（淘天：CMR＋直營、物流及其他）", "百萬人民幣"), "qc": ("中國即時零售（淘寶閃購、盒馬）", "百萬人民幣"), "intl": ("國際電商", "百萬人民幣"),
         "ws": ("全球批發", "百萬人民幣"), "ecg": ("阿里巴巴電商集團營收", "百萬人民幣"), "cloud": ("AI 雲與算力服務營收", "百萬人民幣"),
         "ail": ("AI 實驗室與應用營收", "百萬人民幣"), "oth": ("所有其他營收", "百萬人民幣"), "unal": ("未分配營收", "百萬人民幣"), "elim": ("分部間抵銷營收", "百萬人民幣"),
         "rev": ("合併營收", "百萬人民幣"), "chk_seg": ("檢查：分部合計 − 合併營收", "百萬人民幣"), "chk_sub": ("檢查：電商集團子線合計 − 電商集團", "百萬人民幣"),
         "m_ecg": ("電商集團經調整 EBITA 利益率", "%"), "e_ecg": ("電商集團經調整 EBITA", "百萬人民幣"), "m_cl": ("AI 雲 EBITDA 利益率（＝EBITA＋雲端折舊）", "%"),
         "e_cloud": ("AI 雲經調整 EBITA（＝雲營收 x EBITDA 利益率 − 雲端折舊）", "百萬人民幣"), "e_ail": ("AI 實驗室與應用經調整 EBITA（負＝虧損）", "百萬人民幣"),
         "e_oth": ("所有其他經調整 EBITA", "百萬人民幣"), "e_ue": ("未分配＋分部間抵銷 EBITA", "百萬人民幣"), "ebita": ("經調整 EBITA 合計", "百萬人民幣"),
         "sbc": ("非現金股份薪酬", "百萬人民幣"), "ebit": ("EBIT（DCF 用＝經調整 EBITA − 非現金股份薪酬）", "百萬人民幣"), "amort": ("無形資產攤銷", "百萬人民幣"),
         "oi": ("營業利益（不含商譽減值與一次性項目；實績年＝US GAAP）", "百萬人民幣"), "om": ("營業利益率", "%"),
         "capex": ("資本支出（購置物業及設備）", "百萬人民幣"), "cx_cl": ("其中雲端資本支出", "百萬人民幣"), "cx_nc": ("其中非雲端資本支出", "百萬人民幣"),
         "dep_cl": ("雲端折舊（隨雲端資本支出滾動）", "百萬人民幣"), "dep_nc": ("非雲端折舊", "百萬人民幣"), "da": ("折舊合計", "百萬人民幣"),
         "ebitda": ("經調整 EBITDA（＝經調整 EBITA＋折舊）", "百萬人民幣"), "cl_ebitda": ("AI 雲 EBITDA", "百萬人民幣"),
         "cl_turn": ("雲營收 ÷ 近 5 年雲端資本支出合計", "倍"), "cl_pay": ("雲端回本比＝雲營收 ÷（近 5 年雲端資本支出 x Tokenomics 年持有成本率，Analogy）", "倍"),
         "ai_net": ("AI 淨效果（EBITA 層：AI 雲 EBITA ＋ AI 實驗室與應用 EBITA）", "百萬人民幣"),
         "cogs": ("營業成本（近四季比率）", "百萬人民幣"), "gp": ("毛利", "百萬人民幣"), "opx": ("營業費用（淨，殘差＝毛利 − 營業利益）", "百萬人民幣"),
         "nonop": ("營業外淨額（實績年含投資市值變動與減值；預測年＝In 頁 fin_net）", "百萬人民幣"), "pbt": ("稅前利益（含權益法損益）", "百萬人民幣"),
         "tax": ("所得稅", "百萬人民幣"), "ni": ("稅後淨利（合計）", "百萬人民幣"),
         "nia": ("稅後淨利（歸屬母公司）（實績＝普通股股東應佔淨利；預測＝合計 x (1 − 非控制性權益占比)）", "百萬人民幣"), "eps": ("EPS（應佔淨利 ÷ 評價日股數，人民幣／股）", "人民幣")}
PCT = {"m_ecg", "m_cl", "om"}
PR = {}
row = 9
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
SK = lambda k: f"Seg!$K${SGR[k]}"
HY = lambda c, k: f"Hist!{c}{HR_[k]}"
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        if j < 3:
            hc = "CDE"[j]
            f["rev"] = f"={HY(hc, 'y_rev')}"; f["ebita"] = f"={HY(hc, 'y_ebita')}"; f["sbc"] = f"={HY(hc, 'y_sbc')}"
            f["ebit"] = f"={c}{R['ebita']}-{c}{R['sbc']}"
            f["oi"] = f"={HY(hc, 'y_oi')}"; f["amort"] = f"={HY(hc, 'y_amort')}"
            f["capex"] = f"={HY(hc, 'y_capex')}"; f["cx_cl"] = f"={c}{R['capex']}*{I('cl_sh')}"; f["cx_nc"] = f"={c}{R['capex']}-{c}{R['cx_cl']}"
            f["da"] = f"={HY(hc, 'y_dep')}"; f["ebitda"] = f"={c}{R['ebita']}+{c}{R['da']}"
            f["cogs"] = f"={HY(hc, 'y_cogs')}"
            f["pbt"] = f"={HY(hc, 'y_pbt')}+{HY(hc, 'y_eqm')}"; f["nonop"] = f"={c}{R['pbt']}-{c}{R['oi']}"
            f["tax"] = f"={HY(hc, 'y_tax')}"; f["ni"] = f"={HY(hc, 'y_ni')}"; f["nia"] = f"={HY(hc, 'y_att')}"
        else:
            if j == 3:
                for k_ in ("cne", "qc", "intl", "ws", "cloud", "ail", "oth", "unal", "elim"):
                    f[k_] = f"={SK(k_)}"
                f["e_ecg"] = f"={SK('e_ecg')}"; f["e_cloud"] = f"={SK('e_cloud')}"; f["e_ail"] = f"={SK('e_ail')}"; f["e_oth"] = f"={SK('e_oth')}"
                f["e_ue"] = f"={SK('e_unal')}+{SK('e_elim')}"
                f["m_ecg"] = f"={c}{R['e_ecg']}/{c}{R['ecg']}"
                f["m_cl"] = f"=({c}{R['e_cloud']}+{c}{R['dep_cl']})/{c}{R['cloud']}"
                f["sbc"] = f"=Q!P{QROW['sbc']}"; f["amort"] = f"=Q!P{QROW['amort']}"
                f["capex"] = f"=Q!P{QROW['capex']}"; f["cx_cl"] = f"={c}{R['capex']}*{I('cl_sh')}"; f["cx_nc"] = f"={c}{R['capex']}-{c}{R['cx_cl']}"
                f["da"] = f"=Q!P{QROW['dep']}"; f["dep_cl"] = f"={c}{R['da']}*{I('cl_sh')}"; f["dep_nc"] = f"={c}{R['da']}-{c}{R['dep_cl']}"
                f["cogs"] = f"=Q!P{QROW['cogs']}"; f["nonop"] = f"=Q!M{QROW['pbt']}+Q!M{QROW['eqm']}-Q!M{QROW['oi']}+{I('fin_net')}/2"
                f["oi"] = f"=Q!M{QROW['oi']}+Q!O{QROW['oi']}"
                f["tax"] = f"=Q!M{QROW['tax']}+Q!O{QROW['tax']}"
            else:
                f["cne"] = f"={p}{R['cne']}*(1+{path('cne28', 'cne33', c)})"
                f["qc"] = f"={p}{R['qc']}*(1+{path('qc28', 'qc33', c)})"
                f["intl"] = f"={p}{R['intl']}*(1+{path('intl28', 'intl33', c)})"
                f["ws"] = f"={p}{R['ws']}*(1+{I('ws_g')})"
                f["cloud"] = f"={p}{R['cloud']}*(1+{scn(s, 'cg28')}+({scn(s, 'cg33')}-{scn(s, 'cg28')})*{c}${CR})"
                f["ail"] = f"={p}{R['ail']}*(1+{path('ail28', 'ail33', c)})"
                f["oth"] = f"={p}{R['oth']}*(1+{I('oth_g')})"
                f["unal"] = f"={p}{R['unal']}"
                f["elim"] = f"={I('elim_pct')}*({c}{R['ecg']}+{c}{R['cloud']}+{c}{R['ail']}+{c}{R['oth']})"
                f["m_ecg"] = f"={scn(s, 'me28')}+({scn(s, 'me33')}-{scn(s, 'me28')})*{c}${CR}"
                f["e_ecg"] = f"={c}{R['ecg']}*{c}{R['m_ecg']}"
                f["m_cl"] = f"=$F{R['m_cl']}+({scn(s, 'mc33')}-$F{R['m_cl']})*{c}${TR}/6"
                f["e_cloud"] = f"={c}{R['cloud']}*{c}{R['m_cl']}-{c}{R['dep_cl']}"
                f["e_ail"] = f"=-({scn(s, 'al28')}+({scn(s, 'al33')}-{scn(s, 'al28')})*{c}${CR})"
                f["e_oth"] = f"={c}{R['oth']}*{path('mo28', 'mo33', c)}"
                f["e_ue"] = f"={I('ue_pct')}*{c}{R['rev']}"
                f["sbc"] = f"={I('sbc_pct')}*{c}{R['rev']}"; f["amort"] = f"={I('amort_pct')}*{c}{R['rev']}"
                f["oi"] = f"={c}{R['ebit']}-{c}{R['amort']}"
                _cxb = f"{c}{R['cloud']}*{path('cxi28', 'cxi33', c)}"
                f["cx_cl"] = f"={_cxb}" if j <= 5 else f"=IF({I('cx_mode')}=1,{p}{R['cx_cl']}*(1+{I('cx_chg') if j <= 7 else 0}),{_cxb})"   # cx_mode＝1：FY2029（涵蓋曆年 2028 年大半，公司說的高峰尾端）之後改用金額路徑（敏感度）
                f["cx_nc"] = f"={I('ncx_pct')}*({c}{R['rev']}-{c}{R['cloud']})"
                f["capex"] = f"={c}{R['cx_cl']}+{c}{R['cx_nc']}"
                # 折舊：dep_sl＝1 為直線法（FY2027E 既有折舊逐年遞減到 0，之後每年資本支出自次年起按年限平均攤提；第一年與舊式相同），只供 Sens 揭露；基準仍為餘額遞減滾動，理由見 In 頁 dep_sl。
                for _d, _x, _l in (("dep_cl", "cx_cl", "life"), ("dep_nc", "cx_nc", "life_nc")):
                    _k = j - 3
                    _old = f"{p}{R[_d]}+({p}{R[_x]}-{p}{R[_d]})/{I(_l)}"
                    _sl = f"$F{R[_d]}*MAX(0,1-{_k}/{I(_l)})" + "".join(f"+{CL[j - _i]}{R[_x]}/{I(_l)}*MAX(0,MIN(1,{I(_l)}-{_i - 1}))" for _i in range(1, _k + 1))
                    f[_d] = f"=IF({I('dep_sl')}=1,{_sl},{_old})"
                f["da"] = f"={c}{R['dep_cl']}+{c}{R['dep_nc']}"
                f["cogs"] = f"={I('cogs_pct')}*{c}{R['rev']}"
                f["nonop"] = f"={I('fin_net')}"
                f["tax"] = f"=MAX(0,{c}{R['pbt']})*{I('tax')}"
            f["ecg"] = f"={c}{R['cne']}+{c}{R['qc']}+{c}{R['intl']}+{c}{R['ws']}"
            f["rev"] = f"={c}{R['ecg']}+{c}{R['cloud']}+{c}{R['ail']}+{c}{R['oth']}+{c}{R['unal']}+{c}{R['elim']}"
            f["chk_seg"] = f"={c}{R['ecg']}+{c}{R['cloud']}+{c}{R['ail']}+{c}{R['oth']}+{c}{R['unal']}+{c}{R['elim']}-{c}{R['rev']}" if j > 3 else f"={c}{R['rev']}-Q!P{QROW['rev']}"
            f["chk_sub"] = f"={c}{R['cne']}+{c}{R['qc']}+{c}{R['intl']}+{c}{R['ws']}-{c}{R['ecg']}" if j > 3 else f"={c}{R['ecg']}-Seg!$K${SGR['ecg']}"
            f["ebita"] = f"={c}{R['e_ecg']}+{c}{R['e_cloud']}+{c}{R['e_ail']}+{c}{R['e_oth']}+{c}{R['e_ue']}"
            f["ebit"] = f"={c}{R['ebita']}-{c}{R['sbc']}"
            f["ebitda"] = f"={c}{R['ebita']}+{c}{R['da']}"
            f["cl_ebitda"] = f"={c}{R['e_cloud']}+{c}{R['dep_cl']}"
            cum = "+".join(f"{CL[jj]}{R['cx_cl']}" for jj in range(max(0, j - 4), j + 1))
            f["cl_turn"] = f"={c}{R['cloud']}/({cum})"
            f["cl_pay"] = f"={c}{R['cloud']}/(({cum})*{I('tk_hold')})"
            f["ai_net"] = f"={c}{R['e_cloud']}+{c}{R['e_ail']}"
            f["eps"] = f"={c}{R['ni']}*(1-{I('nci_pl')})/{I('sh_val')}"
            if j >= 3:
                f["nia"] = f"={c}{R['ni']}*(1-{I('nci_pl')})"
            if j > 3:
                f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"
                f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            else:
                f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"
                f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
        f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        f["gp"] = f"={c}{R['rev']}-{c}{R['cogs']}"; f["opx"] = f"={c}{R['gp']}-{c}{R['oi']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.00" if k in ("cl_turn", "cl_pay", "eps") else "#,##0.0")

# 標準損益表（情境 B）
row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；US GAAP 合併，百萬人民幣，EPS 人民幣／股）", BOLD, HDR)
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
           ("opx", "營業費用（淨，含攤銷、減值與其他利得）", "百萬人民幣", lambda c, j: f"={c}{RB['opx']}"), ("oi", "營業利益", "百萬人民幣", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額，含權益法損益）", "百萬人民幣", lambda c, j: f"={c}{RB['nonop']}"), ("pti", "稅前利益", "百萬人民幣", lambda c, j: f"={c}{RB['pbt']}"),
           ("tax", "所得稅", "百萬人民幣", lambda c, j: f"={c}{RB['tax']}"),
           ("ni", "稅後淨利（合計）", "百萬人民幣", lambda c, j: f"={c}{RB['ni']}"), ("nia", "稅後淨利（歸屬母公司）", "百萬人民幣", lambda c, j: f"={c}{RB['nia']}"),
           ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（應佔淨利 ÷ 評價日股數，人民幣／股；FY2024A–FY2026A 未列，見 Hist 頁應佔淨利）", "人民幣", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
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
put(PL, f"A{row}", "標準損益表口徑：US GAAP 合併；實績年營業利益含商譽減值與一次性項目（FY2027E 上半年含商譽減值 4,458 與歐盟罰款準備），預測年不預測減值。實績年營業外淨額含投資市值變動（FY2027 上半年利息及投資收益 82,309），預測年只計現金收益、權益法損益與利息費用，故 FY2027E 淨利含上半年實績的投資利得。營業費用為殘差（毛利 − 營業利益）。EPS＝合計淨利 x（1 − nci_pl）÷ 評價日股數。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × 預測年度；差額，百萬人民幣）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[3:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：子線合計 − 分部（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_sub']})" for c in CL[3:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加；非現金股份薪酬已計為費用、不加回；虧損年度不認列稅盾）", BOLD)
put(DC, "A2", "金額百萬人民幣。期中折現；FY2027 只計評價日（2026-09-30）之後的下半年 stub（Q 頁 O 欄：EBIT、折舊與 In 頁下半年資本支出）。折舊分雲端與非雲端兩池，各自隨前期資本支出滾動（PL 頁）。EBIT 不含投資收益與權益法損益，投資已在股權橋。NOPAT＝EBIT − MAX(0, EBIT) x 稅率（DCF 規格 v1.1）。收支關卡的 FY2027 只計評價日之後（v0.2；舊口徑改 In 頁 gate_old＝1）。", None)
put(DC, "A4", "項目", BOLD, HDR); put(DC, "B4", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(DC, f"{CL[j]}4", y, BOLD, HDR)
put(DC, "A5", "期間占比（FY2027＝評價日至年底；其餘 1；FY2027 PV 用 stub 現金流，不乘此比例）")
put(DC, "A6", "折現期間（年，期中）")
put(DC, "A7", "折現因子（WACC）")
for j in range(3, 10):
    c = CL[j]
    if j == 3:
        put(DC, f"{c}5", f"=({I('fye27')}-{I('val_date')})/365", None, None, "0.000")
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
    for k, lab in (("oi", "EBIT（經調整 EBITA − 非現金股份薪酬；不含投資收益與權益法損益）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) × 稅率（虧損年度不認列稅盾）"), ("da", "＋折舊"), ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2027 下半年 stub FCFF（下半年 EBIT 稅後 ＋ 折舊 − 下半年資本支出）"), ("pv", "FCFF 現值（FY2027 取 stub）"), ("int", "稅後利息費用（有息債務 x 稅前負債成本 x (1 − 稅率)；FY2027 只計評價日之後）"),
                   ("div", "股利（每股股利 ÷ 港元兌人民幣 x 流通股數）"), ("gfc", "收支關卡用 FCFF（FY2027 只計評價日之後的 stub；gate_old＝1 時取全年）"), ("inc", "稅後現金利息收入（期初流動資金 x 收益率 x (1 − 稅率)；流動資金隨前期收支差滾動，低於 0 以 0 計）"),
                   ("gap", "收支差：關卡用 FCFF − 稅後利息 ＋ 利息收入 − 股利")):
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
            put(DC, f"{c}{rows['stub']}", f"=Q!O{QROW['ebit_x']}-MAX(0,Q!O{QROW['ebit_x']})*{I('tax')}+Q!O{QROW['dep']}-{I('capex_2h')}", None, None, "#,##0.0")
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['stub']}*{c}$7", None, None, "#,##0.0")
        else:
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*(Val!$B$KDROW)*(1-{I('tax')})" + (f"*IF({I('gate_old')}=1,1,{c}$5)" if j == 3 else ""), None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}/{I('fxh')}*(1+{I('dps_g')})^{j-3}*{I('sh_out')}" + (f"*{I('gate_old')}" if j == 3 else ""), None, None, "#,##0.0")
        # 收支關卡（v0.2）：FY2027 上半年收支已在評價日的現金與債務裡，只計下半年；FY2026 年度股利於 7 月發放（下半年不發），FY2027 的股利計 0。
        put(DC, f"{c}{rows['gfc']}", (f"=IF({I('gate_old')}=1,{c}{rows['fcff']},{c}{rows['stub']})" if j == 3 else f"={c}{rows['fcff']}"), None, None, "#,##0.0")
        _open = I('liq') if j == 3 else f"MAX(0,{I('liq')}+SUM(${CL[3]}{rows['gap']}:{p}{rows['gap']}))"
        put(DC, f"{c}{rows['inc']}", f"=(1-{I('gate_old')})*{I('y_cash')}*{_open}*(1-{I('tax')})" + (f"*{c}$5" if j == 3 else ""), None, None, "#,##0.0")
        put(DC, f"{c}{rows['gap']}", f"={c}{rows['gfc']}-{c}{rows['int']}+{c}{rows['inc']}-{c}{rows['div']}", None, None, "#,##0.0")
    row += 1
DC.column_dimensions["A"].width = 60

# =====================================================================================
# CF 頁：收支關卡
# =====================================================================================
CF = S["CF"]
put(CF, "A1", "CF — 收支關卡（個股模型原則第 10 節第 63 條）：FY2027–FY2031 五年（3 月制；對應曆年制規則的 FY2026–FY2030，同 TCS 樣板）評價日之後的 FCFF − 稅後利息費用 ＋ 稅後利息收入 − 股利 合計；三情境並排，B 為基準", BOLD)
put(CF, "A2", "v0.2 兩處一起改：(1) FY2027 只計評價日（2026-09-30）之後的半年，因為上半年支出已經反映在同日的現金與債務；(2) 加計現金及其他流動投資的稅後利息收入（期初餘額隨收支差滾動）。股利＝每股股利 x 流通股數，每年 7 月發放一次，FY2027 下半年沒有發放；回購可裁量，不計入。最下列保留舊口徑對照。關卡不通過表示五年自由現金流不足以支付利息與股利，不代表付不出錢：帳上另有現金及其他流動投資約 4,879 億人民幣，關卡規則不計本金。")
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(CF, f"{L(j+1)}4", h, BOLD, HDR)
CFR = {}
rr = 5
for k, lab in (("gfc", "FY2027–FY2031 FCFF 合計（FY2027 只計評價日之後）"), ("int", "FY2027–FY2031 稅後利息費用 合計"), ("inc", "FY2027–FY2031 稅後利息收入 合計"), ("div", "FY2027–FY2031 股利 合計")):
    CFR[k] = rr
    put(CF, f"A{rr}", lab)
    for s, c in zip("ABC", "BCD"):
        put(CF, f"{c}{rr}", f"=SUM(DCF!{CL[3]}{DR[s][k]}:{CL[7]}{DR[s][k]})", None, None, "#,##0.0")
    rr += 1
CFR["gate"] = rr
put(CF, f"A{rr}", "收支關卡 A／B／C（FY2027 評價日後–FY2031：FCFF − 稅後利息 ＋ 利息收入 − 股利 合計，百萬人民幣）", BOLD)
for s, c in zip("ABC", "BCD"):
    put(CF, f"{c}{rr}", f"={c}{CFR['gfc']}-{c}{CFR['int']}+{c}{CFR['inc']}-{c}{CFR['div']}", None, None, "#,##0.0")
rr += 2
CFR["old"] = rr
put(CF, f"A{rr}", "對照：舊口徑合計 A／B／C（FY2027 計全年、不計利息收入；不作判定）")
for s, c in zip("ABC", "BCD"):
    _r = DR[s]; _rg = lambda k: f"DCF!{CL[3]}{_r[k]}:{CL[7]}{_r[k]}"
    _iy = f"DCF!{CL[4]}{_r['int']}"      # 利息與股利每年固定基準，舊口徑 FY2027 也計全年
    put(CF, f"{c}{rr}", f"=SUM({_rg('fcff')})-5*{_iy}-SUM(DCF!{CL[4]}{_r['div']}:{CL[7]}{_r['div']})-{I('dps0')}/{I('fxh')}*{I('sh_out')}", None, None, "#,##0.0")
CF.column_dimensions["A"].width = 70
# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
put(V, "A1", "Val — 目標價（股價基準日＋12 個月；港元／股）＝DCF（情境加權）x 權重 ＋ Comparable（同業中位 P/S x 相對倍數 x TTM 營收，情境加權）x 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），評價日 2026-09-30，推到目標時點；人民幣估值以 In 頁港元兌人民幣轉為港元。股權橋＝EV＋現金及其他流動投資＋股權投資（帳面 x 係數）＋權益法投資（含螞蟻，帳面 x 係數）− 有息債務 − 非控制性與夾層權益。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2027E 與 FY2028E 依已過天數加權），不扣非控制性權益（市值口徑；v0.2）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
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
               ("kdat", "稅後負債成本（有息債務）"), ("emkt", "股權市值（百萬人民幣，現價 ÷ 港元兌人民幣 x 評價日股數）"), ("dmkt", "有息債務（百萬人民幣）"), ("we", "股權權重"), ("wacc", "WACC"),
               ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2034 NOPAT＝MAX(0, FY2033 NOPAT x (1 + g))（持續虧損不外推到永續）"), ("tv", "永續價值＝NOPAT(FY2034) x (1 − g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋現金及其他流動投資（公司定義，不含受限現金；2026-09-30）"),
               ("fvnc", "＋股權投資（帳面 x 估值係數）"), ("fvu", "＋權益法投資（含螞蟻集團；帳面 x 估值係數）"), ("debt", "− 有息債務（銀行借款、票據、可轉債、可交換債）"),
               ("nci", "− 非控制性權益與夾層權益"), ("eqv", "股權價值"), ("shr", "每股價值（人民幣，評價日）"), ("shv", "每股價值（港元，評價日）"), ("shvf", "加權用每股價值（港元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（港元；現金、投資 − 債務 − 非控制權益）"), ("dcf12", "DCF 情境價值推到 12 個月後（港元；加權用每股價值 x (1+ke) − 股利）"),
               ("tvck", "終值假設是否自洽（DCF 規格 v1.1 檢查列）：終端年（FY2033）EBIT 為正且情境企業價值排序 A≥B≥C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 股數（G6，與 PS／PSG 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（歷史 PS 與 PSG 幾何平均）"),
               ("ttm_el", "目標日在 FY2028 內已過比例（TTM＝比例 x FY2028E ＋ (1 − 比例) x FY2027E）"), ("rel", "相對倍數（歷史 PS 與 PSG 幾何平均，Derived）")):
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
               ("own_pe", "本公司現行本益比（現價 ÷ 情境 B FY2028E EPS）"),
               ("rm_geo", "歷史相對倍數基準 相對倍數（PS 與 PSG 兩讀數幾何平均；Derived，歷史相對倍數資料庫）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x 成長比）"),
               ("rm_g", f"　成長比（本公司 ÷ 同業中位的 TTM 營收年增；取 {RMG['growth_ratio']['quarter']} 季，同業 {RMG['growth_ratio']['n_peers']} 家：{'、'.join(RMG['growth_ratio']['peers_used'])}）"), ("rm_cg", f"　本公司 TTM 營收年增（{RMG['growth_ratio']['quarter']}；同口徑，剔除高鑫零售與銀泰）"), ("rm_pg", "　同業中位 TTM 營收年增"), ("rm_div", "　兩讀數差異（相對）")):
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
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2028E 本益比（分母＝情境 B 模型，港元換算）"),
               ("gate_A", "收支合計 A（百萬人民幣，CF 頁）"), ("gate_B", "收支合計 B"), ("gate_C", "收支合計 C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（EBITA 層：AI 雲 EBITA＋AI 實驗室與應用 EBITA）FY2033E：A／B／C（百萬人民幣）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "AI 雲營收 FY2033E：A／B／C（百萬人民幣）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2033E EBITA 層：情境 A − 情境 C（百萬人民幣）"); r += 1
VR["kl_B"] = r; put(V, f"A{r}", "AI 實驗室與應用經調整 EBITA FY2033E：A／B／C（百萬人民幣；負＝虧損）"); r += 1
VR["kn_B"] = r; put(V, f"A{r}", "雲端回本比 FY2030E：A／B／C（雲營收 ÷ 近 5 年雲端資本支出 x Tokenomics 年持有成本率；Analogy）"); r += 1
VR["ai_ref"] = r; put(V, f"A{r}", "Tokenomics 口徑對照：FY2027E 雲端資本支出折合 GW（B＝GW，＝雲端資本支出 ÷ 匯率 ÷ IF_CapexTotal；C＝FY2027E 雲端資本支出，百萬人民幣；D＝FY2027E 雲端回本比）"); r += 1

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
put(V, f"B{VR['ttm_el']}", f"=({I('tp_date')}-DATE(2027,3,31))/365", None, None, "0.000")
NONOP_KEYS = ("ncash", "fvnc", "fvu", "debt", "nci")
for s in "ABC":
    c = SCOL[s]; D_ = DR[s]; R = PR[s]
    nsum = "+".join(f"{c}{VR[k]}" for k in NONOP_KEYS)
    put(V, f"{c}{VR['pvx']}", f"=SUM(DCF!{CL[3]}{D_['pv']}:{CL[9]}{D_['pv']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['nop33']}", f"=MAX(0,DCF!{CL[9]}{D_['nopat']}*(1+$B${VR['g']}))", None, None, "#,##0.0")
    put(V, f"{c}{VR['tv']}", f"={c}{VR['nop33']}*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['pvtv']}", f"={c}{VR['tv']}*DCF!{CL[9]}7*(1+$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(V, f"{c}{VR['ev']}", f"={c}{VR['pvx']}+{c}{VR['pvtv']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['tvsh']}", f'=IF({c}{VR["ev"]}<=0,"N/M",{c}{VR["pvtv"]}/{c}{VR["ev"]})', None, None, "0.0%")
    put(V, f"{c}{VR['evf']}", f"=IF({I('ev_floor')}=1,MAX(0,{c}{VR['ev']}),{c}{VR['ev']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ncash']}", f"={I('liq')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['fvnc']}", f"={I('inv_l')}*{I('hc_l')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['fvu']}", f"={I('inv_u')}*{I('hc_u')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-{I('debt0')}", None, None, "#,##0.0")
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
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['cloud']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl_B']}", f"=PL!{CL[9]}{R['e_ail']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kn_B']}", f"=PL!{CL[6]}{R['cl_pay']}", None, None, "0.00")
_ebt = [f"PL!{CL[9]}{PR[s]['ebit']}" for s in "ABC"]
put(V, f"B{VR['tvck']}", f'=IF(AND({_ebt[0]}>0,{_ebt[1]}>0,{_ebt[2]}>0,B{VR["ev"]}>=C{VR["ev"]},C{VR["ev"]}>=D{VR["ev"]}),"自洽","終值假設不自洽：該情境 DCF 不作估值依據")')
put(V, f"C{VR['ai_ref']}", f"=PL!{CL[3]}{PR['B']['cx_cl']}", None, None, "#,##0")
put(V, f"B{VR['ai_ref']}", f"=C{VR['ai_ref']}/{I('fxu')}/1000/{I('tk_cx')}", None, None, "0.00")
put(V, f"D{VR['ai_ref']}", f"=PL!{CL[3]}{PR['B']['cl_pay']}", None, None, "0.00")
put(V, f"B{VR['own_ps']}", f"=B{VR['emkt']}/Q!N{QROW['rev']}", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['own_pe']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['px']}/(PL!{CL[4]}{PR['B']['eps']}*{I('fxh')}))", None, None, "0.0")
for k_, v_, f_ in (("rm_geo", f"=SQRT(B{VR['rm_ps']}*B{VR['rm_psg']})", "0.000"), ("rm_ps", RMG["ps_reading"], "0.000"), ("rm_psg", f"={PSG_MED!r}*B{VR['rm_g']}", "0.000"), ("rm_g", f"=B{VR['rm_cg']}/B{VR['rm_pg']}", "0.000"),
                   ("rm_cg", f"={I('g_lfl')}", "0.0%"), ("rm_pg", f"={I('peer_g')}", "0.0%"), ("rm_div", f"=MAX(B{VR['rm_ps']},B{VR['rm_psg']})/MIN(B{VR['rm_ps']},B{VR['rm_psg']})-1", "0.0%")):
    put(V, f"B{VR[k_]}", v_, None if isinstance(v_, str) else BLUE, None, f_)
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
put(V, f"B{VR['gate_chk']}", f'=IF(B{VR["gate_val"]}<0,"不通過（情境 B 評價日到 FY2031 的現金收支合計 "&TEXT(B{VR["gate_val"]},"#,##0")&" 百萬人民幣，已扣利息與股利、加計利息收入）","通過")')
put(V, f"B{VR['rec']}", f'=IF(AND(B{VR["gate_val"]}<0,OR(B{VR["val_rating"]}="買進",B{VR["val_rating"]}="強力買進")),"收支不足",B{VR["val_rating"]})')
notes = {"tpdcf": "三情境 DCF 推到目標時點（扣期間股利），依權重 25／50／25 加權；人民幣估值以港元兌人民幣換算", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 已發行股數；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"9988.HK {PXD} 收盤（Yahoo Finance 日線，單一來源）", "cons": "StockAnalysis 2026-11-24：40 位分析師平均每 ADS 157.63 美元，換算每股港元；只作對照",
         "up": "", "upc": "", "tier": "五級固定規則", "val_rating": "僅依上檔空間級距", "gate_val": "同 CF 頁收支關卡 B（FY2027–FY2031 評價日之後的 FCFF − 稅後利息 ＋ 利息收入 − 股利）", "gate_chk": "合計小於 0＝不通過；先看收支再看估值（原則第 63 條）", "rec": "收支關卡不通過且估值評等為買進或強力買進時為收支不足（原則第 63 條）；其餘＝估值評等"}
labs = {"tpdcf": "DCF 目標價（情境加權）", "tpcomp": "Comparable 目標價（P/S 主腿，情境加權）", "tp": "目標價（DCF 與 Comparable 加權）", "px": f"現價（{PXD} 收盤）", "cons": "市場共識目標價（財報後，對照）",
        "up": "上檔空間：加權目標價", "upc": "上檔空間：Comparable 目標價", "tier": "上檔空間級距", "val_rating": "估值評等（依加權目標價上檔空間）", "gate_val": "入不敷出判定用收支合計（百萬人民幣，FY2027–FY2031）", "gate_chk": "入不敷出判定", "rec": "投資建議"}
for k in labs:
    put(V, f"A{VR[k]}", labs[k]); put(V, f"E{VR[k]}", notes[k])
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 70; V.column_dimensions["D"].width = 40

# =====================================================================================
# RevDCF
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2029–FY2033 統一 EBIT 利益率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2029–FY2033 EBIT 利益率為線性（EBIT 為正時），故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2033 利益率線性變動。現價隱含 EV＝現價市值扣現金及其他流動投資、投資（含係數），加有息債務與非控制權益。另列 Comparable 的隱含倍數與現價的對照。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（港元）"), ("eqt", "現價隱含股權價值（百萬人民幣）"), ("evr", "現價隱含企業價值 EV（扣現金及其他流動投資與投資，加有息債務、非控制權益）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2029–FY2033 EBIT 利益率"), ("m0", "模型情境 B FY2029–FY2033 平均 EBIT 利益率"), ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2029 營收（百萬人民幣）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-{I('liq')}-{I('inv_l')}*{I('hc_l')}-{I('inv_u')}*{I('hc_u')}+{I('debt0')}+{I('nci_v')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RBd['rev']}*(1-{I('tax')})+DCF!{c}{DB['da']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['wc']})*DCF!{c}$7")
    parts.append(f"({m})*PL!{CL[9]}{RBd['rev']}*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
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
put(RV, f"A{r}", f'="現價隱含 FY2029–FY2033 EBIT 利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型情境 B 平均 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 百萬人民幣，現價 P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC = S["Recon"]
put(RC, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC, "A2", "公司指引：只有定性與目標（FY27Q2 電話會議：明年雲收入成長 30%–45%、2028 曆年 50% 以上、2030 年對外雲收入 1,000 億美元且利潤率 20% 以上；即時零售明年虧損減半、FY2029 轉盈；2028 年下半年自由現金流轉正）。財報後共識：FY2027 營收 1.11 兆、非 GAAP EPS 每 ADS 42.48 人民幣（StockAnalysis 2026-11-24）；FY2028 共識未取得（付費頁，未找到）。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "共識（財報後）", "差距（模型 ÷ 共識 − 1）", "說明"]):
    put(RC, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, mod, cons, note, fm in (("rev27", "合併營收", f"=PL!{CL[3]}{RBd['rev']}", f"={I('cons_rev27')}", "共識：StockAnalysis 平均（頁面捨入到 0.01 兆）", "#,##0.0"),
                                    ("oi27", "營業利益（US GAAP；含上半年商譽減值）", f"=PL!{CL[3]}{RBd['oi']}", None, "共識：未找到（GAAP 營業利益）", "#,##0.0"),
                                    ("eps27", "EPS（人民幣／股）", f"=PL!{CL[3]}{RBd['eps']}", f"={I('cons_eps27')}", "共識為非 GAAP（每 ADS 42.48 ÷ 8）；模型為 GAAP 應佔淨利 ÷ 評價日股數，含上半年投資市值利得，口徑不同", "0.00"),
                                    ("rev28", "合併營收", f"=PL!{CL[4]}{RBd['rev']}", None, "共識：未找到", "#,##0.0"),
                                    ("oi28", "營業利益", f"=PL!{CL[4]}{RBd['oi']}", None, "共識：未找到", "#,##0.0"), ("eps28", "EPS（人民幣／股）", f"=PL!{CL[4]}{RBd['eps']}", None, "共識：未找到", "0.00"),
                                    ("cx27", "資本支出", f"=PL!{CL[3]}{RBd['capex']}", None, "共識：未找到；FY27 上半年 118,123（購置物業及設備）", "#,##0"),
                                    ("cx28", "資本支出", f"=PL!{CL[4]}{RBd['capex']}", None, "共識：未找到；三年 380 十億以上計畫（Interested-party）", "#,##0")):
    RCR[k] = r
    put(RC, f"A{r}", lab); put(RC, f"B{r}", "FY2027E" if k.endswith("27") else "FY2028E")
    put(RC, f"C{r}", mod, None, None, fm)
    if cons:
        put(RC, f"D{r}", cons, None, None, fm); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    else:
        put(RC, f"D{r}", "未找到"); put(RC, f"E{r}", "—")
    put(RC, f"F{r}", note)
    r += 1
r += 1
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
RCR["gd"] = r
put(RC, f"A{r}", "公司目標對照：2030 年對外雲收入（Interested-party）vs 模型 FY2031E（2030-04～2031-03）AI 雲營收 x 對外占比", BOLD)
for c_, h_ in zip("CDEF", ("模型（情境 B）", "公司目標", "差距（模型 ÷ 目標 − 1）", "說明")):
    put(RC, f"{c_}{r}", h_, BOLD)
r += 1
RCR["gdv"] = r
put(RC, f"A{r}", "對外雲收入 FY2031E（十億美元）")
_ext = lambda s_: f"PL!{CL[7]}{PR[s_]['cloud']}*{I('cl_ext_sh')}/{I('fxu')}/1000"
put(RC, f"C{r}", "=" + _ext("B"), None, None, "0.0"); put(RC, f"D{r}", f"={I('cl_tgt')}", None, None, "0.0"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
put(RC, f"F{r}", FX("對外占比取 FY27Q2（Derived，十億元捨入數）；情境 A ", T0("ROUND(" + _ext("A") + ",1)", "0.0"), "、情境 C ", T0("ROUND(" + _ext("C") + ",1)", "0.0"), "；目標為曆年 2030，模型年度晚一季"))
r += 2
RCR["q4"] = r
put(RC, f"A{r}", "FY27 下半年年增（模型）vs FY27 上半年年增（實績）", BOLD)
for c_, h_ in zip("CDF", ("模型下半年年增", "實績上半年年增", "說明")):
    put(RC, f"{c_}{r}", h_, BOLD)
r += 1
put(RC, f"A{r}", "合併營收年增"); put(RC, f"C{r}", f"=Q!O{QROW['rev']}/(Q!H{QROW['rev']}+Q!I{QROW['rev']})-1", None, None, "0.0%"); put(RC, f"D{r}", f"=Q!M{QROW['rev']}/(Q!F{QROW['rev']}+Q!G{QROW['rev']})-1", None, None, "0.0%"); put(RC, f"F{r}", "C＝模型下半年 ÷ FY26 下半年 − 1；D＝FY27 上半年實績年增（Q 頁）")
r += 1
put(RC, f"A{r}", "經調整 EBITA 年增"); put(RC, f"C{r}", f"=Q!O{QROW['ebita']}/(Q!H{QROW['ebita']}+Q!I{QROW['ebita']})-1", None, None, "0.0%"); put(RC, f"D{r}", f"=Q!M{QROW['ebita']}/(Q!F{QROW['ebita']}+Q!G{QROW['ebita']})-1", None, None, "0.0%"); put(RC, f"F{r}", "FY26 下半年為補貼高峰（FY26Q4 經調整 EBITA 只有 5,102），所以模型下半年年增很高")
r += 2
RCR["h1"] = r
put(RC, f"A{r}", "FY27 上半年實績占模型 FY2027E", BOLD); r += 1
RCR["h1v"] = r
put(RC, f"A{r}", "FY27 上半年營收實績（百萬人民幣）"); put(RC, f"C{r}", f"=Q!M{QROW['rev']}", None, None, "#,##0.0"); put(RC, f"F{r}", "Q 頁（Verified）")
r += 1
put(RC, f"A{r}", "上半年占模型 FY2027E 營收比例"); put(RC, f"C{r}", f"=C{RCR['h1v']}/C{RCR['rev27']}", None, None, "0.0%"); put(RC, f"F{r}", "FY2026 上半年占全年 48.4%；過高代表下半年預測偏低")
r += 2
RCR["tpc"] = r
put(RC, f"A{r}", "目標價對照（Interested-party，賣方預估）", BOLD); r += 1
put(RC, f"A{r}", "共識平均目標價（StockAnalysis 2026-11-24，每股港元）"); put(RC, f"D{r}", f"={I('cons_tp')}", None, None, "0.00"); put(RC, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC, f"F{r}", "40 位分析師；每 ADS 157.63 美元 ÷ 8 x 美元兌港元")
r += 2
RCR["rv"] = r
put(RC, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC, f"C{r}", SOL["label"] if SOL else "待 sens_alibaba.py 反解"); put(RC, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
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
put(RC, f"E{SB['pv']}", "股票薪酬加回＝占營收比 x 營收，加到 FCFF（FY2027 取下半年約二分之一年）；永續價值同比例")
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
put(RC, f"A{r}", "未找到：FY2028 共識（付費頁）、新口徑 FY2026 第三四季分部、即時零售單獨虧損、雲端占資本支出與折舊比例、AI 相關收入毛利、千問 App 用量、第二個股價來源、官方中國 10 年期國債收盤值（見研究包）。")
RC.column_dimensions["A"].width = 70; RC.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。組合案另列：雲端組合案（雲成長與利益率同改 C 值）、電商組合案。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，百萬人民幣）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_DEF = []
SCN_RANGED = {r_[0] for r_ in IN_ROWS if r_[0] in NAMES_SCN and (r_[3] is not None or r_[5] is not None)}   # 有區間的情境輸入也各跑低／高案
_FULL = {}
for r_ in IN_ROWS:   # 「情境 B：同上」在 Sens 頁寫全名
    if r_[0] != "#" and r_[0].endswith("_A"): _last = r_[1].split("：", 1)[-1]
    if r_[0] != "#" and r_[0][-2:] in ("_B", "_C") and "同上" in r_[1]: _FULL[r_[0]] = r_[1].replace("同上", _last)
for row_ in IN_ROWS:
    if row_[0] == "#": continue
    k, lab, unit, lo, base, hi = row_[:6]
    if k in NAMES_SCN and k not in SCN_RANGED or k in SENS_SKIP or k in SENS_NOMODEL: continue
    for side, v in (("低", lo), ("高", hi)):
        if v is None or (not isinstance(base, str) and base == v): continue
        if isinstance(v, str): continue
        ex = ""
        SENS_DEF.append((k, side, {k: v}, _FULL.get(k, lab) + ex, f"基準 → {v}"))
SENS_DEF.append(("rel_adj,ps_only", "低", {"rel_adj": RMG["sens"]["ps_only"]}, "相對倍數只用 PS 讀數（歷史相對中位）", f"rel_adj＝{RMG['sens']['ps_only']:.3f}"))
SENS_DEF.append(("rel_adj,book", "低", {"rel_adj": RMG["geo_base"]}, "相對倍數的成長比用帳面成長（未剔除高鑫零售與銀泰處分，舊版做法）", f"rel_adj＝{RMG['geo_base']:.3f}"))
SENS_DEF.append(("rel_adj,raw", "高", {"rel_adj": GEO_LFL}, "相對倍數不夾在近 20 季範圍（同口徑成長）", f"rel_adj＝{GEO_LFL:.3f}"))
SENS_DEF.append(("rel_adj,one", "低" if REL_B > 1 else "高", {"rel_adj": 1.0}, "相對倍數＝1.00（G16 第 3 節第 5 條診斷案）", "rel_adj＝1.000"))
SENS_DEF.append(("hc_u,zero", "低", {"hc_u": 0.0}, "權益法投資（含螞蟻集團）估值係數＝0（DCF 規格第 3a 節：非上市投資設 0 案）", "hc_u＝0"))
SENS_DEF.append(("dep_sl,mc33", "高", {"dep_sl": 1, "mc33_A": 0.50, "mc33_B": 0.44, "mc33_C": 0.38}, "折舊改直線法，且 FY2033 雲端 EBITDA 利益率同時上調 8 個百分點（情境 B 雲端 EBITA 利益率約 14%，與最近一季 14.5% 相近）", "dep_sl＝1、mc33＝0.50／0.44／0.38"))
SENS_DEF.append(("rel_adj,ps_low", "低", {"rel_adj": RMG["sens"]["ps_low"]}, "相對倍數取自身近 20 季相對 P/S 最低值", f"rel_adj＝{RMG['sens']['ps_low']:.3f}"))
SENS_DEF.append(("cx_mode,cx_chg", "低", {"cx_mode": 1, "cx_chg": -0.10}, "FY2029 高峰後雲端資本支出金額每年降 10%、連兩年，之後持平（雲營收不變）", "cx_mode＝1；cx_chg＝−10%"))
SENS_DEF.append(("cl_bear", "低", {"cg28_B": 0.28, "cg33_B": 0.06, "mc33_B": 0.30}, "雲端組合案：情境 B 的雲成長與利益率改用情境 C 值（cg28_B＝0.28、cg33_B＝0.06、mc33_B＝0.30）", "cg28_B、cg33_B、mc33_B＝C 值"))
SENS_DEF.append(("ecg_bear", "低", {"me28_B": 0.19, "me33_B": 0.19}, "電商組合案：情境 B 的電商利益率改用情境 C 值（me28_B＝me33_B＝0.19，補貼戰延續）", "me28_B、me33_B＝0.19"))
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
    put(SE, f"G{r}", "重算值（sens_alibaba.py）" if cs else "未重算")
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
_fpk = [(i_, k) for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR and k not in ("px", "fxh", "fxu", "rf")]
terms = [f"{(i_ % 7) + 1}*In!E{INR[k]}" for i_, k in _fpk]
put(SE, f"D{r}", "=" + "+".join(terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）"); put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_alibaba.py；現價、匯率與 rf 不入指紋，每週換價不觸發 STALE）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
_nd = dict(num_inputs)
fp_val = sum(((i_ % 7) + 1) * _nd[k][4] for i_, k in _fpk)
BUILD_ID = "alibaba-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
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


_GR = RMG["growth_ratio"]
_so = (SENS or {}).get("cases", {}).get("rel_adj,ps_only|低")


def _tier(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


if _so:
    _upo = _so["tp"] / sg("px")[1] - 1
    PSO_TXT = f"只用 PS 讀數時（Sens ps_only 案，rel_adj＝{RMG['sens']['ps_only']:.3f}）：加權目標價 {_so['tp']:.2f} 港元、上檔空間 {_upo:+.1%}、評等 {_tier(_upo)}、投資建議 {_so['rec']}"
else:
    PSO_TXT = "只用 PS 讀數的加權目標價待 SENS=1 重跑"
DIR_UNDET = False
DIR_TXT = ""
if _so and SENS:
    _px = sg("px")[1]
    _tb, _tp_ = SENS["base_tp"], _so["tp"]
    _ub, _up_ = _tb / _px - 1, _tp_ / _px - 1
    DIR_UNDET = _tier(_ub) != _tier(_up_)
    DIR_TXT = (f"基準（PS 與 PSG 幾何平均並夾在近 20 季範圍，相對倍數 {REL_B:.3f}）加權目標價 {_tb:.2f} 港元、上檔空間 {_ub:+.1%}、評等 {_tier(_ub)}；只用 PS 讀數（相對倍數 {RMG['sens']['ps_only']:.3f}）加權目標價 {_tp_:.2f} 港元、上檔空間 {_up_:+.1%}、評等 {_tier(_up_)}。")
DIR_BANNER = ("方向未定（兩讀數評等落在不同級距）：" + DIR_TXT + " 判準於看結果前寫定：兩讀數評等不同級距即標方向未定並列兩讀數，不另換方法；主表仍依規格取基準。") if DIR_UNDET else ""
PB_ = PR["B"]
put(RD, "A1", FX("阿里巴巴集團（9988；ADS BABA）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), f"（本版未預設投資觀點；Tokenomics 快照 {TKV}）"))
put(RD, "A2", ("方向未定（兩讀數評等不同級距，並列見 A51）。" if DIR_UNDET else "") + f"v{VER}（{BUILDDATE.isoformat()}）改五處：(1) FY2028 雲端資本支出占雲營收 48% → 60%，使 FY2028 資本支出不低於 FY2027；之後金額隨雲營收上升到 FY2032，比公司『投資高峰在 2027–2028 年』的說法保守；(2) 收支關卡只計評價日之後並加計現金利息收入；(3) 同業比較不再扣非控制權益；(4) 同業比較每股除以已發行股數；(5) 相對倍數的成長比改用同口徑成長，剔除高鑫零售與銀泰處分。逐項影響見 README.md。v0.1.1（2026-12-23）：股權投資改用期中報告附註 7、票據與可轉債、可交換債改用面額（債務合計 {DEBT0:,.0f} 百萬人民幣）、補獎勵股明細。v0.1 要點（首版，2026-12-21）：樣板＝騰訊（整家公司、港股、人民幣報表），依 G16 規則與 DCF 標準規格 v1.1.4。會計年度結束於 3 月 31 日：FY2027＝2026-04～2027-03，FY2027E＝上半年實績（FY27Q1、Q2）＋下半年預測。"
              f"市場輸入建置時讀資料檔：9988.HK 與匯率 {PXD} 收盤（Yahoo Finance）、中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，{RF['tag']}）、同業中位 P/S 取 {PXD} 現價口徑（{len(PSP['peers'])} 家）、歷史相對倍數方法 v2（同口徑成長，夾後 {REL_B:.3f}）。"
              "分部採 FY27Q1 起的新報告分部：電商集團（中國電商＝淘天、中國即時零售、國際電商、全球批發）、AI 雲與算力服務（阿里雲＋平頭哥）、AI 實驗室與應用（通義千問模型、千問 App、QwenWork）、所有其他（segments.json）。"
              "DCF（標準 FCFF）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%。目標價為每股普通股港元（1 ADS＝8 股）。")
put(RD, "A3", FX("命題：阿里巴巴的價值取決於一件事：AI 雲收入能不能長得比算力折舊快。FY27Q2 AI 雲營收年增 53%、雲端 EBITA 利益率 14.5%，但 FY27 上半年資本支出 118 十億人民幣、自由現金流 −79 十億，公司說投資高峰落在曆年 2027–2028 年（Interested-party）。"
                 "電商本業負責供應現金：即時零售補貼高峰的 FY26Q2 電商集團 EBITA 利益率只有 5.9%，FY27 上半年回到 19.5%。模型因此假設 FY2028 雲端資本支出占雲營收仍有 ", T0(I("cxi28"), "0%"), "，之後比例逐年下降，但金額仍隨雲收入增加到 FY2032，比公司說的高峰時點保守；雲收入成長由 38% 走到 12%。",
                 "市場的看法：現價隱含 FY2029–FY2033 EBIT 利益率只有 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，低於 FY2024、FY2025 實績約 16%，等於假設補貼戰與高折舊長期不退；模型情境 B 平均為 ", T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "（Assumed）。差異在我們認為電商利益率已經回升，雲端資本密集度會在高峰後下降。",
                 "結論：加權目標價 ", T0(Vv("tp"), "0.00"), " 港元，上檔 ", T0(Vv("up"), "+0.0%;-0.0%"), "，但評價日之後到 FY2031 的現金收支合計為 ", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣，依規則投資建議為", e(Vv("rec")), "。"))
put(RD, "A4", FX("核心問題的數字：FY2033E AI 淨效果（EBITA 層：AI 雲＋AI 實驗室）三情境 ", T0(Vv("ai_B"), "#,##0"), "／", T0(Vv("ai_B", "C"), "#,##0"), "／", T0(Vv("ai_B", "D"), "#,##0"),
                 " 百萬人民幣；FY2033E AI 雲營收 ", T0(Vv("ai_net"), "#,##0"), "／", T0(Vv("ai_net", "C"), "#,##0"), "／", T0(Vv("ai_net", "D"), "#,##0"), "；FY2030E 雲端回本比（Tokenomics 年持有成本口徑，Analogy）",
                 T0(Vv("kn_B"), "0.00"), "／", T0(Vv("kn_B", "C"), "0.00"), "／", T0(Vv("kn_B", "D"), "0.00"), " 倍（大於 1＝雲營收足以支付該批算力的資本回收與營運成本）；FY2027E 回本比 ", T0(Vv("ai_ref", "D"), "0.00"), " 倍。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 港元（9988.HK，",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤）；" + ("方向未定：只用 PS 讀數時評等不同（見 A51）；" if DIR_UNDET else "") + "收支合計（FY2027–FY2031，情境 B）", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（港元）；市場共識目標價 ", T0(Vv("cons"), "0.00"), " 港元（Interested-party，對照）。"))
put(RD, "A7", FX("觀察二：現價隱含企業價值 ", T0(f"RevDCF!B{RVR['evr']}", "#,##0"), " 百萬人民幣，隱含 FY2029–FY2033 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，模型情境 B 為 ",
                 T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "；WACC ", T0(Vv("wacc"), "0.00%"), "（CN 無風險利率 ", T0(I("rf"), "0.00%"), "、β ", T0(I("beta"), "0.00"), "），永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"), "。"))
put(RD, "A8", FX("觀察三（資本支出）：資本支出 FY2027E ", T0(f"PL!{CL[3]}{PB_['capex']}", "#,##0"), "、FY2028E ", T0(f"PL!{CL[4]}{PB_['capex']}", "#,##0"), " 百萬人民幣；FY2027E 雲端資本支出以 Tokenomics 每 GW 資本支出（IF_CapexTotal，GB300 基準，Analogy）折合約 ",
                 T0(Vv("ai_ref"), "0.00"), " GW；折舊由 FY2026A ", T0(f"PL!{CL[2]}{PB_['da']}", "#,##0"), " 升到 FY2030E ", T0(f"PL!{CL[6]}{PB_['da']}", "#,##0"), "；情境 B 雲端 EBITA 利益率 FY2028E ",
                 T0(f"PL!{CL[4]}{PB_['e_cloud']}/PL!{CL[4]}{PB_['cloud']}", "0.0%"), "、FY2033E ", T0(f"PL!{CL[9]}{PB_['e_cloud']}/PL!{CL[9]}{PB_['cloud']}", "0.0%"), "。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 港元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"),
                 "；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍。"))
put(RD, "A10", FX("觀察五（電商）：情境 B 電商集團 EBITA 利益率 FY2027E ", T0(f"PL!{CL[3]}{PB_['m_ecg']}", "0.0%"), " → FY2028E ", T0(f"PL!{CL[4]}{PB_['m_ecg']}", "0.0%"), " → FY2033E ", T0(f"PL!{CL[9]}{PB_['m_ecg']}", "0.0%"),
                  "；FY2027E 營收 ", T0(f"Recon!C{RCR['rev27']}", "#,##0"), " 百萬人民幣，對共識 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "；上半年實績占 ", T0(f"Recon!C{RCR['h1v'] + 1}", "0.0%"), "。"))
put(RD, "A11", FX(("方向未定。" if DIR_UNDET else ""), "橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 港元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）；DCF ", T0(Vv("tpdcf"), "0.00"), "、Comparable ", T0(Vv("tpcomp"), "0.00"),
                  " 港元。雲成長、雲端利益率、電商利益率、資本支出路徑與永續成長率為 Assumed。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，港元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含非營運淨資產每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "：現金及其他流動投資、股權與權益法投資扣債務與非控制權益；P/S 主腿不加）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "）。"))
put(RD, "A13", "情境分化依據：A／B／C 只在 AI 雲（FY2028 成長 45%／38%／28%、FY2033 成長 18%／12%／6%、FY2033 EBITDA 利益率 42%／36%／30%）、AI 實驗室與應用虧損（FY2028 30／40／50 十億、FY2033 −15〔獲利〕／10／35 十億）與電商集團 EBITA 利益率（FY2028 22.5%／21%／19%、FY2033 25%／22.5%／19%）分化；"
              "FY2028 起雲端資本支出＝雲營收 x 資本密集度（三情境同一比例路徑），所以 A 的資本支出也較高。依據：管理層稱明年雲收入成長 30%–45%、2028 曆年 50% 以上、2030 年對外雲收入 1,000 億美元且利潤率 20% 以上；即時零售明年虧損減半、FY2029 轉盈（均為 Interested-party，電話會議）。分化幅度為判斷，不是觀測值；權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格與樣板的偏離：(1) 分部採 FY27Q1 起新口徑；公司只重編前一年同季，FY2026 第三、四季沒有新口徑，故 FY2024A–FY2026A 只列合併數，分部從 FY2027E 起推導；(2) FY2027E 下半年＝最新季水準持平（FY27Q2 x 2），中國電商另乘舊口徑 CMR 的下半年季節性、雲另加 h_cloud；"
              "(3) EBIT（DCF）＝經調整 EBITA − 非現金股份薪酬，不扣無形資產攤銷與商譽減值（收購會計、非現金）；營業利益另扣攤銷；(4) 雲端折舊以 cl_sh 拆出，雲端 EBITDA 利益率由 FY2027E 校準（雲端 EBITA＋雲端折舊）後線性走到情境值；(5) 收支關卡期間取 FY2027–FY2031（3 月制，同 TCS 樣板），FY2027 只計評價日之後的半年，並計入現金利息收入；(6) 租賃負債不另扣：US GAAP 下營業租賃成本已在營業費用內（已反映在 EBIT 與 FCFF），再從股權價值扣租賃負債會重複計算；(7) 資本支出採公司自由現金流口徑（購置物業及設備，不含辦公園區的土地使用權與在建工程）；FY2026 公司資本支出總額 126,063、自由現金流口徑 122,021，差 4,042 為辦公園區（Verified，FY2026 年度業績公告），FY27 上半年差 32；模型不預測辦公園區支出。")
put(RD, "A15", "路線歸屬：阿里巴巴是整家公司模型（電商與雲平台），模型檔放 software_ai/alibaba、讀法同騰訊；AI 軟體地圖 v0.2 覆蓋檢視把它列為待建模、主圖 AI 算力地圖（大型雲買方），整合時依地圖決定（見 README.md 整合待辦）。資本支出只作現金流項與 Tokenomics 單位成本對照，不推算 GPU 或電力需求。")
OPT_RSU = round(sg("opt_out")[1] + sg("rsu_out")[1], 3)
put(RD, "A16", FX("已知限制：新口徑 FY2026 第三、四季分部、即時零售單獨虧損、雲端占資本支出與折舊比例、AI 相關收入毛利、千問 App 用量、FY2028 共識均未找到（見 research_alibaba.md）；", "Tokenomics 單位成本為美國 GPU 架構口徑，與阿里雲自研晶片和國產 GPU 不同（Analogy）。", f"未行使購股權 {sg('opt_out')[1]:.3f} 與未歸屬股份單位 {sg('rsu_out')[1]:.3f} 百萬股沒有另加；若全部另加且不計行權收入，加權目標價約 ", T0(f"{Vv('tp')}*{I('sh_val')}/({I('sh_val')}+{OPT_RSU})", "0.00"), " 港元（基準 ", T0(Vv("tp"), "0.00"), "）。"))
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家。逾期值仍列入，下次改版更新。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("Seg→PL", "FY27 上半年分部實績、下半年持平規則（h_cne、h_cloud、h_hold）", "FY2027E 各分部營收與 EBITA", "最新季水準持平；不外推改善或惡化"),
       ("In→PL", "AI 雲成長（情境）、雲端 EBITDA 利益率（情境）、雲端占比 cl_sh", "AI 雲營收、雲端 EBITA", "成長↑→營收↑；EBITA＝營收 x 利益率 − 雲端折舊"),
       ("In→PL", "資本支出 FY2027 下半年絕對值；FY2028 起雲端資本密集度（FY2028 起點線性降到 FY2033）、非雲端占比；折舊年限", "資本支出、雲端與非雲端折舊", "資本支出↑→折舊↑→EBITA↓"),
       ("In→PL", "Tokenomics 年持有成本率（IF_HoldEcon÷IF_CapexTotal，Analogy）", "雲端回本比", "回本比＜1＝雲營收不足以回收該批算力"),
       ("In→PL", "電商集團利益率（情境）、各電商子線成長", "電商集團營收與 EBITA", "即時零售減虧→利益率↑；補貼戰延續→持平"),
       ("In→PL", "AI 實驗室與應用虧損（情境）、營收成長", "AI 實驗室 EBITA", "虧損↓→EBITA↑"),
       ("PL→DCF", "EBIT、折舊、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數、投資係數", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（9988.HK，{FN.CLOSES_EXTRA}，Yahoo Finance，單一來源；ADS 對照 {sg('px_ads')[1]:.2f} 美元）；港元兌人民幣 {FN.FXH:.4f}（美元兌港元 {FN.PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {FN.PXUSDCNY['rate']:.4f}，{FN.PXUSDHKD['date']} 收盤）；中國 10 年期國債 {RF['value']:.2%}（{RF['date']}，Trading Economics，非官方收盤、單一來源）。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 港元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF({Vv("ev","C")}<0,"是","否")'), "；現價隱含企業價值為負：", e(f'IF(RevDCF!B{RVR["evr"]}<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'), "）；終值自洽檢查：", e(Vv("tvck")), "；永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"),
                  e(f'IF({Vv("tvsh","C")}>0.8,"（超過 80%，標示）","")'), "。FY2027 營收對共識 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "（公司無數值指引，不適用 10% 界線）。",
                  "診斷：WACC ", T0(Vv("wacc"), "0.00%"), " 很低（CN 無風險利率與 β ", T0(I("beta"), "0.00"), "），RONIC＝WACC 下永續價值約為 NOPAT 的 ", e(f'TEXT(1/{Vv("wacc")},"0.0")'), " 倍，β 與 ERP 兩案可見其幅度；",
                  "股權橋加入現金及其他流動投資與投資（含係數）合計 ", e(f'TEXT(({Vv("ncash","C")}+{Vv("fvnc","C")}+{Vv("fvu","C")})/1000,"#,##0")'), " 十億人民幣，扣債務與非控制權益後每股 ", T0(Vv("nonop_ps", "C"), "0.00"), " 港元。資本支出高峰期 FCFF 為負，DCF 價值集中在 FY2030 以後與永續段。"))
put(RD, "A31", "重判觸發點：(1) FY27Q3（2026-12 季，約 2027-02 公布）AI 雲年增低於 40% 或雲端 EBITA 利益率低於 FY27Q2 的 14.5%；(2) 電商集團 EBITA 利益率跌破 18%（補貼戰再起）或即時零售減虧不如指引；(3) FY2028 資本支出指引或 380／480 十億計畫更新；(4) 出口管制使 20 GW 算力目標下修（管理層已提及）；(5) AI 實驗室與應用虧損未隨千問 App 變現收斂。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("雲端資本支出回收不足", "是（雲成長、雲端利益率、資本密集度、回本比）", "FY27 上半年資本支出 118 十億、自由現金流 −79 十億；折舊季增 14%", "雲營收年增、雲端 EBITA 利益率、折舊"),
         ("即時零售補貼戰延續", "是（電商集團利益率，情境 C）", "美團、京東競爭；公司稱明年虧損減半（Interested-party）", "電商集團 EBITA 利益率、CMR 同口徑成長"),
         ("AI 實驗室長期虧損", "是（三情境虧損路徑）", "FY27 上半年虧損 24.4 十億；千問 App 推論成本上升", "AI 實驗室與應用 EBITA"),
         ("晶片出口管制與算力供給", "部分（雲成長區間、資本支出區間）", "管理層稱 20 GW 目標可能下修", "資本支出、自研晶片進度"),
         ("投資組合與螞蟻集團價值波動", "是（股權與權益法投資係數）", "股權投資約 336 十億、權益法投資 193 十億（帳面）", "投資市值、螞蟻利潤"),
         ("增發稀釋", "是（評價日股數已含 2026-08 配售 710 百萬股）", "配售價 112.70 港元，高於現價", "月報表股數")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Seg／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{VDATE}_阿里巴巴個股模型_v{VER}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，PS 與 PSG，方法 v2）：相對倍數基準 ", T0(Vv("rel"), "0.000"), "＝兩讀數幾何平均 ", T0(Vv("rm_geo"), "0.000"), "（PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "、PSG 讀數 ", T0(Vv("rm_psg"), "0.000"),
                  f"）夾在自身近 20 季 {PS_LO:.3f} 到 {PS_HI:.3f} 之間，Comparable 主腿為 P/S 口徑（G6）。兩讀數差 ", T0(Vv("rm_div"), "0%"), e(f'IF({Vv("rm_div")}>0.3,"，大於 30%","，未超過 30%")'),
                  "。成長比 ", T0(Vv("rm_g"), "0.000"), "＝本公司同口徑近四季營收年增 ", T0(I("g_lfl"), "0.0%"), f"（剔除高鑫零售與銀泰；帳面 {_GR['company_g']:.1%}）÷ 同業中位 {_GR['peer_median_g']:.1%}（{_GR['quarter']} 季同業 {_GR['n_peers']} 家：{'、'.join(_GR['peers_used'])}）。同業名單在看結果前定好：中國電商（拼多多、京東）、即時零售（美團）、中國雲與 AI 平台（騰訊、百度）、全球電商與雲（Amazon）。歷史 PSG 仍是帳面口徑，沒有重算；", PSO_TXT, "。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 港元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 港元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 港元；非現金股份薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived；低於 15%，G13 延伸期收斂不適用），主模型已計為費用，加回讀數只作對照。"))
put(RD, "A43", FX("股數（DCF 規格第 3a 節）：基準取 2026-11-30 港交所月報表已發行股份 ", T0(I("sh_val"), "#,##0"), " 百萬股（Verified；含 2026-08 配售 710 百萬股與股份獎勵預發股，近於完全攤薄）；Sens 低案＝配售後基本股數推估、高案＝加 FY27Q2 攤薄差。FY27Q2 加權攤薄 19,777 只含配售約 1.5 個月，不用。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑）乘相對倍數乘目標日 TTM 營收，除以已發行股數，再以港元兌人民幣換算。本公司現行 P/S 取 ADS 市值 ÷ 資料商美元 TTM 營收（peer_ps.d）。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。騰訊列沿用 peer_ps.d 的 TTM 營收 938,309 百萬港元，對應 2026-09-30 季（核對：騰訊個股模型事實總帳 2025Q4–2026Q3 四季合計 802,950 百萬人民幣 x 港元兌人民幣 1.168＝約 938,150，差 0.02%；該檔備註寫的『推定 2026-06-30』不成立，以季末欄 2026-09-30 為準）。敏感度加一案：同業 P/S＝資料庫最近一季中位。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：現金流為人民幣，讀 software_ai/data/market_params_" + FN.PX.DATE + ".json 的 CN＝" + f"{RF['value']:.2%}（{RF['date']}，{RF['tag']}，單一來源）；ERP 5%，β＝港股同業快手（Blume 1.18）與騰訊（Blume 0.83）的中位數 1.01（Analogy，區間 0.80–1.30；沿用 2026-12-19 專案預設，美團同法）；資料商 ADS β 0.43（對美國大盤）明顯偏低，只作對照；永續成長 2.0%（人民幣名目，區間 1.5%–2.5%）；稅後負債成本＝（CN＋利差 1%）x（1 − 稅率）。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：阿里巴巴公開的 AI 需求端證據：FY27Q2 資本支出 50.5 十億、FY27Q1 67.7 十億人民幣；AI 相關產品收入 17.9 十億（年化 71.7 十億）；管理層 20 GW 算力目標可能因出口管制下修；自研真武 V900 晶片 2027 年第一季商用（均為 Interested-party 或 Verified 公告文字）。")
put(RD, "A48", "未找到／未查（缺哪個數字）：新口徑 FY2026 第三四季分部；即時零售單獨虧損；雲端占資本支出與折舊比例；AI 相關收入毛利；千問 App 用量與 token；FY2028 共識；第二個股價來源；中債官方 10 年期收盤。")
put(RD, "A49", "量測到的事實（Verified，逐列見 Q、Seg 頁與 facts_alibaba.csv）：季度與年度 US GAAP 科目、新口徑分部營收與 EBITA（四季）、資產負債表、資本支出、股利、月報表股數；Interested-party：經調整 EBITA 與自由現金流（公司非 GAAP）、現金及其他流動投資、AI 相關收入、雲對外成長、管理層目標、共識；"
              "Derived：折舊、EBIT、其他財務投資、股權投資、比率參數；Assumed（區間見 In 頁）：下半年調整、各分部成長、情境雲成長與利益率、AI 實驗室虧損、電商利益率、資本支出路徑、雲端占比、折舊年限、投資係數、ERP、永續成長率、情境權重；Analogy：Tokenomics 單位成本。")
put(RD, "A50", "DCF 標準規格 v1.1.4 套用：(1) NOPAT＝EBIT − MAX(0, EBIT) x 稅率；(2) Val 頁『終值假設是否自洽』檢查列；(3) 第 3a 節：非營業權益投資計入（股權投資、權益法投資各乘 Assumed 係數，Sens 含權益法投資設 0 案）、受限現金排除、有息債務中的票據與可轉債取面額、非控制性與夾層權益扣除。")
if DIR_UNDET:
    put(RD, "A51", DIR_BANNER)
_SC = list((SENS or {}).get("cases", {}).items())
_LB = lambda k: (lambda d: (d[3].split("（")[0] + ("（" + {"低": "取低值", "高": "取高值"}[d[1]] + "）" if d[1] in ("低", "高") else "")) if d else k)(next((x for x in SENS_DEF if f"{x[0]}|{x[1]}" == k), None))
_PS = [(k, v) for k, v in _SC if isinstance(v.get("gate"), (int, float)) and v["gate"] >= 0]
_BG = max(_SC, key=lambda kv: kv[1].get("gate", -1e18)) if _SC else None
if _PS:
    _GTX = "；通過的案例：" + "、".join(f"「{_LB(k)}」（合計 {v['gate']:+,.0f} 百萬人民幣，投資建議 {v['rec']}）" for k, v in _PS) + "。所以能推翻收支不足的是資本支出：FY2028 占比較低，或高峰之後金額真的下降；雲成長、利益率與估值參數在 In 頁區間內都推翻不了"
elif _BG:
    _GTX = f"（最好的是「{_LB(_BG[0])}」，合計 {_BG[1]['gate']:,.0f} 百萬人民幣，仍為負）。所以營運觀察在 In 頁區間內都推翻不了收支不足"
else:
    _GTX = "（敏感度未重算）"
put(RD, "A52", FX("失效條件（可觀察）：收支不足由收支關卡決定（評價日之後到 FY2031 的 FCFF − 稅後利息 ＋ 利息收入 − 股利，情境 B ", T0(Vv("gate_B"), "#,##0"), " 百萬人民幣）；敏感度 ", str(len(_SC)), " 案中收支關卡通過 ", str(len(_PS)), " 案", _GTX,
                  "；另一條路是關卡口徑改變（例如計入帳上現金及其他流動投資 ", T0(I("liq"), "#,##0"), " 百萬人民幣，已列為待判斷）。估值評等（", e(Vv("val_rating")), "）的推翻條件見重判觸發點。"))
put(RD, "A53", FX("待判斷（交專案負責人）：收支關卡是否計入帳上現金及其他流動投資（", T0(I("liq"), "#,##0"), " 百萬人民幣，約 4,880 億人民幣；公司定義）。本版照規則不計，情境 B 關卡為 ",
                  T0(Vv("gate_B"), "#,##0"), "；若計入，關卡結果會改變，是否為「淨現金大、刻意投資期」的公司另訂口徑由專案判斷。這項不通過是規則結果，不代表有償債風險。"))
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_alibaba.py → data/facts_alibaba.csv、data/research_alibaba.md"), ("Tokenomics 快照", f"data/{SNAPF}（{TKV}；import_tokenomics.py --check 重現）"),
                              ("官方資料", "阿里巴巴業績公告（SEC EDGAR 6-K 附件 99.1，FY25Q3–FY27Q2）、港交所股份發行人月報表（2026-10、2026-11）；URL 見 facts_alibaba.csv 出處欄"),
                              ("現價與匯率", f"{FN.CLOSES_EXTRA}（9988.HK）、software_ai/data/px/closes_{FN.PX.DATE}.csv（ADS、匯率）"),
                              ("利率與 β", f"software_ai/data/market_params_{FN.PX.DATE}.json（CN）、StockAnalysis 統計頁"), ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw、peer_ps.d/{FN.PX.DATE}/alibaba.csv、out/alibaba.json）"),
                              ("管理層說法", "FY27Q2 電話會議逐字稿（Nasdaq 轉載）、The Standard 2026-05-13、The Next Web 2026-08-23")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW, "SGR": SGR,
          "SEGCHK": SEGCHK, "SEG_EB_CHK": SEG_EB_CHK, "HCHK1": HCHK1, "HCHK2": HCHK2,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
