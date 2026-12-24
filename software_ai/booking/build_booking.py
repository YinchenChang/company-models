#!/usr/bin/env python3
"""Booking Holdings（NASDAQ：BKNG）個股模型 v0.2：命題（AI 代理可能直接替使用者比價訂房、繞過 Booking 的搜尋入口並壓低抽成；
但供給端〔飯店庫存、評論、會員〕與支付也可能讓它成為代理的後端）＋營收推導（間夜數 x 每間夜總預訂額＝總預訂額；
商家／代理總預訂額 x 各自抽成率＝商家營收、代理營收；廣告及其他另列）→ 損益 → DCF／P/S 主腿 → 目標價（美元，每股）。

用法：
  python3 software_ai/booking/build_booking.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_booking.py 逐案整本重算用）
本版未預設投資觀點。金額＝百萬美元（US GAAP），會計年度＝曆年；股數與每股數字一律為 2026-04-02 一拆二十五後口徑。
歷史數字取自 facts_booking.py（同一份資料寫出 data/facts_booking.csv）；寫死的輸入由 data/inputs/in.csv 擁有。樣板：software_ai/shopify/（版面、檢查與流程；
平台抽成結構 GMV x 抽成率）；美股口徑參照 software_ai/hubspot/。Tokenomics：不適用（Booking 的 AI 命題作用在訂房入口與抽成率，不是算力單位成本；見 README）。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_booking as FN  # noqa: E402

VER = "0.2"
PXDATE = FN.PXDATE
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 24)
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
            OVR[k] = float(v)
        except ValueError:
            OVR[k] = datetime.date.fromisoformat(v)

BLUE = Font(color="0000FF")
BOLD = Font(bold=True)
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = PatternFill("solid", fgColor="D9EAD3")
RMG = FN.RMG
PSP = FN.PSP
RF = FN.PXRF

wb = openpyxl.Workbook()
wb.remove(wb.active)
S = {n: wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "Hist", "PL", "DCF", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
YRS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
C0 = 3
CL = [L(C0 + i) for i in range(10)]  # C..L；j=3 ＝ FY2026E（前三季實績＋第四季預測）


def put(ws, ref, v, font=None, fill=None, fmt=None, wrap=False):
    c = ws[ref]
    c.value = v
    if font: c.font = font
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    if wrap: c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


QD = FN.QDATA
def qsum(k, a, b): return sum(v for v in QD[k][a:b] if v is not None)
GB9 = qsum("gbm", 5, 8) + qsum("gba", 5, 8)
GB9P = qsum("gbm", 1, 4) + qsum("gba", 1, 4)
MKR9 = qsum("mkt", 5, 8) / GB9
SOR9 = qsum("so", 5, 8) / GB9
MSH9 = qsum("gbm", 5, 8) / GB9
TM9 = qsum("rmer", 5, 8) / qsum("gbm", 5, 8)
TA9 = qsum("ragc", 5, 8) / qsum("gba", 5, 8)
ADR9 = GB9 / qsum("rn", 5, 8)
ADR9P = GB9P / qsum("rn", 1, 4)
SG = FN.SINGLE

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


QKEYS_ORDER = ["rn", "gbm", "gba", "gb", "rmer", "ragc", "radv", "rftc", "rev", "mkt", "so", "pers", "ga", "it", "fixed", "da", "imp", "trf", "opx", "oi",
               "intexp", "intinc", "oth", "nonop", "pbt", "tax", "ni", "sbc", "ocf", "capex", "fcf", "buyb", "div"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW

sec("A. 日期、現價、股數與資產負債（DCF 規格 v1.1.4 第 3a 節取數規則；股數為一拆二十五後口徑）")
inp("data_date", "資料截止日（最新財報＝Q3 2026，2026-11-03 發布；Q4 2026 預計 2027-02 公布）", "日期", None, DATADATE, None, "Derived", "最新季度實績 Q3 2026；2026-12-24 前無新季度實績（G14 第 5 點）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{FN.PXFILE} 價格日（Yahoo Finance 日線收盤）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "Q3 2026 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "會計年度＝曆年")
inp("px", f"現價（BKNG，NASDAQ，{PXD} 收盤，美元／股）", "美元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利）；單一來源；2026-04-02 一拆二十五後", "0.00")
inp("sh_cover", "流通股數（10-Q 封面 2026-10-26；用於本公司現行 P/S 與 Comparable 每股換算，與同業 P/S 檔、StockAnalysis 市值口徑一致）", "百萬股", None, sg("sh_cover")[1], None, "Verified", sg("sh_cover")[5], "本公司現行 P/S＝現價 x 封面流通股 ÷ 近四季營收；v0.2 起 Comparable 每股價值也除以此值（同業市值＝價格 x 基本流通股）；DCF、WACC 權重與股權橋用稀釋股數 sh_val", "#,##0.0")
inp("sh_out", "流通股數（2026-09-30：發行 1,618 − 庫藏 872）", "百萬股", None, sg("sh_out")[1], None, "Verified", sg("sh_out")[5], "評價日之後的買回不計（現金與股數同一日）；資產負債表以百萬股取整", "#,##0.0")
inp("rsu_n", "未既得限制型股票單位（RSU，2026-09-30）", "百萬股", None, sg("rsu_n")[1], None, "Verified", sg("rsu_n")[5], "", "#,##0.000")
inp("psu_n", "未既得績效股票單位（PSU，2026-09-30）", "百萬股", None, sg("psu_n")[1], None, "Verified", sg("psu_n")[5], "以目前可能達成數計", "#,##0.000")
inp("opt_n", "流通在外員工選擇權（2025-12-31，拆股後）", "百萬股", None, sg("opt_n")[1], None, "Verified", sg("opt_n")[5], "庫藏股法；數量極小", "#,##0.000")
inp("opt_k", "選擇權加權平均履約價（拆股後）", "美元", None, sg("opt_k")[1], None, "Verified", sg("opt_k")[5], "", "0.00")
_sh0 = sg("sh_out")[1]
inp("sh_val", "評價日股數（流通股＋RSU＋PSU＋選擇權庫藏股法增量；低＝流通股、高＝流通股＋全部 RSU、PSU 與選擇權）", "百萬股", _sh0, "=@sh_out@+@rsu_n@+@psu_n@+@opt_n@*MAX(0,1-@opt_k@/@px@)",
    _sh0 + sg("rsu_n")[1] + sg("psu_n")[1] + sg("opt_n")[1], "Derived", "DCF 規格 v1.1.4 第 3a 節：取最接近完全攤薄的股數", "Q3 2026 稀釋加權股數 753（季內平均，含買回前股數，不用）", "#,##0.0")
inp("cash_c", "現金及約當現金（2026-09-30）", "百萬美元", None, sg("cash")[1], None, "Verified", sg("cash")[5], "現金含旅客預付的商家訂房款（遞延商家預訂 6,450 列負債），營運資金性質；按規格全額加入，營運資金另由 wc_k 處理", "#,##0.0")
inp("lti", "長期投資（上市股權 278＋私募股權 157，2026-09-30）", "百萬美元", None, sg("lti")[1], None, "Verified", sg("lti")[5], "股權橋按下列計入比例加入", "#,##0.0")
inp("inv_k", "長期投資計入比例", "%", 0.5, 1.0, 1.0, "Assumed", "上市股權可出售，處分須繳稅、私募流動性低；基準按帳面全額，低案打五折", "只影響股權橋", "0%")
inp("debt_st", "短期債務（2026-09-30，帳面值）", "百萬美元", None, sg("debt_st")[1], None, "Verified", sg("debt_st")[5], "", "#,##0.0")
inp("debt_lt", "長期債務（2026-09-30，帳面值）", "百萬美元", None, sg("debt_lt")[1], None, "Verified", sg("debt_lt")[5], "2026-11-13 發新債（期後；現金與債務同增，不調整）；租賃負債不另扣（營業租賃成本已在營業費用內）", "#,##0.0")
inp("debt0", "有息債務合計（短期＋長期）", "百萬美元", None, "=@debt_st@+@debt_lt@", None, "Derived", "上列兩項相加", "", "#,##0.0")
inp("ftc_liab", "FTC 案應計負債（2026-09-30；尚未支付）", "百萬美元", None, sg("ftc_liab")[1], None, "Verified", sg("ftc_liab")[5], "已在 Q3 2026 損益認列、現金尚未流出 → 股權橋視同債務扣除（評價日之後的現金流不含此項，不重複）", "#,##0.0")
inp("esp_liab", "西班牙 CNMC 罰款應計負債（2026-09-30）", "百萬美元", None, sg("esp_liab")[1], None, "Verified", sg("esp_liab")[5], "上訴中、繳納暫停；同上視同債務", "#,##0.0")
inp("legal_k", "法律應計負債計入股權橋的比例（FTC＋西班牙罰款）", "%", 0.0, 1.0, 1.0, "Assumed", "兩項皆已認列負債、預期以現金支付；低案＝0（假設上訴成功或和解金額已含在營運現金流）；高案＝全額計入（基準已是上限，應計金額上修另列待判斷）", "", "0%")
inp("dps_q4", "第四季已宣告、評價日後支付的每股股利（2026-12-31 支付）", "美元", None, sg("dps_q4")[1], None, "Verified", sg("dps_q4")[5], "只在 DCF 推到目標時點時扣一次（Val 頁 dcf12）；股權橋不再扣，避免重複", "0.00")

sec("B. 營收：間夜數 x 每間夜總預訂額＝總預訂額；商家／代理總預訂額 x 抽成率；廣告及其他（FY2026E 第四季由 Q3 2026 x 上年季節性 x (1＋h_q4) 推得）")
inp("h_q4", "Q4 2026 總預訂額（商家、代理）相對『Q3 2026 x (Q4 2025 ÷ Q3 2025)』的調整", "%", -0.069, -0.06, -0.051, "Assumed",
    "公司 Q4 指引：間夜年增 1%–3%、總預訂額 2%–4%、調整後營收 0%–2%（Interested-party，Recon 頁對照）；季節性外推得總預訂額年增約 9.6%，比指引中點高約 6 個百分點",
    "指引反映 10 月起中東衝突、機票上漲與歐洲局部動盪的需求下修；取 −6% 使總預訂額年增落在指引中點；低／高＝指引下緣 2%／上緣 4%", "0.0%")
inp("h_q4rn", "Q4 2026 間夜數相對『Q3 2026 x (Q4 2025 ÷ Q3 2025)』的調整", "%", -0.054, -0.045, -0.036, "Assumed",
    "公司 Q4 指引：間夜年增 1%–3%（Interested-party）", "取 −4.5% 使間夜年增落在指引中點 2%；低／高＝指引下緣 1%／上緣 3%", "0.0%")
inp("h_q4rv", "Q4 2026 營收（商家、代理、廣告及其他）相對『Q3 2026 x (Q4 2025 ÷ Q3 2025)』的調整", "%", -0.08, -0.071, -0.062, "Assumed",
    "公司 Q4 指引：調整後營收年增 0%–2%（Q4 無 FTC 減項；Interested-party）", "取 −7.1% 使營收年增落在指引中點 1%；低／高＝指引下緣 0%／上緣 2%", "0.0%")
inp("g_rn27", "間夜數年增 FY2027", "%", 0.02, 0.05, 0.08, "Assumed", "間夜年增 FY2024 9.1%、FY2025 8.0%、9M 2026 6.0%、Q3 2026 6.8%（Hist、Q 頁 Derived）；Q4 2026 指引 1%–3%", "中東衝突影響若在 2027 年消退，回到中個位數", "0.0%")
inp("g_rn32", "間夜數年增 FY2032（FY2027 起線性）", "%", 0.02, 0.04, 0.06, "Assumed", "無直接證據；全球旅遊需求年增約中低個位數、線上滲透與另類住宿持續提高", "", "0.0%")
inp("g_ad27", "每間夜總預訂額年增 FY2027（含房價、機票與租車組合、匯率）", "%", 0.0, 0.025, 0.04, "Assumed", f"每間夜總預訂額 FY2024 {165580/1144:.1f}、FY2025 {186107/1235:.1f}、9M 2026 {ADR9:.1f} 美元（9M 年增 {ADR9/ADR9P-1:.1%}，其中匯率約 +2%、固定匯率房價約 +2%、機票成長）", "不預測匯率", "0.0%")
inp("g_ad32", "每間夜總預訂額年增 FY2032（FY2027 起線性）", "%", 0.0, 0.02, 0.035, "Assumed", "無直接證據；約等於美元通膨", "", "0.0%")
inp("ms32", "商家總預訂額占比 FY2032（由 FY2026E 線性）", "%", 0.78, 0.85, 0.90, "Assumed", f"商家占比 FY2023 54.3%、FY2024 62.9%、FY2025 69.9%、9M 2026 {MSH9:.1%}（Booking.com 由代理轉商家模式；Hist、Q 頁 Derived）", "商家模式由 Booking 收款、承擔支付成本（銷售及其他費用↑）、取得支付收益", "0.0%")
inp("tm32", "商家抽成率 FY2032（商家營收 ÷ 商家總預訂額；代理效果前；由 FY2026E 線性）", "%", 0.130, 0.136, 0.140, "Assumed", f"FY2024 13.57%、FY2025 13.65%、9M 2026 {TM9:.2%}（Hist、Q 頁 Derived；不含 FTC 減項）", "含機票等低抽成項目；Agoda、Priceline 商家為主", "0.00%")
inp("ta32", "代理抽成率 FY2032（代理營收 ÷ 代理總預訂額；代理效果前；由 FY2026E 線性）", "%", 0.130, 0.138, 0.145, "Assumed", f"FY2024 13.88%、FY2025 14.21%、9M 2026 {TA9:.2%}（Hist、Q 頁 Derived）", "代理模式＝飯店收款、Booking 收佣金", "0.00%")
inp("g_adv27", "廣告及其他營收年增 FY2027", "%", 0.03, 0.08, 0.12, "Assumed", "FY2024 5.7%、FY2025 11.3%、9M 2026 8.5%（KAYAK 廣告、OpenTable、Booking.com 廣告；Hist、Q 頁 Derived）", "KAYAK 為比價搜尋，最易被 AI 對話取代（2025 年已認列 KAYAK 商譽減損 457）", "0.0%")
inp("g_adv32", "廣告及其他營收年增 FY2032（FY2027 起線性）", "%", 0.0, 0.05, 0.08, "Assumed", "無直接證據", "", "0.0%")
inp("ag26", "AI 代理（大型語言模型與消費者代理）帶來的總預訂額占比 FY2026E", "%", 0.002, 0.005, 0.01, "Assumed", "公司法說：LLM 轉介的間夜「遠低於」Booking.com 間夜的 1%（Interested-party，PhocusWire 整理）", "只作代理效果的起點；FY2026E 實績已含", "0.0%")
inp("agp_A", "情境 A：AI 代理帶來的總預訂額占比 FY2032（由 FY2026E 線性）", "%", 0.05, 0.10, 0.15, "Assumed", "Google AI Mode 2026-08 起在美國提供對話內訂房，Booking.com、Priceline 為夥伴且仍是交易方（Interested-party，Skift）；OpenAI 付費轉介合作", "A＝代理普及較慢（執行長稱消費端代理在歐洲等地可能比預期慢）", "0%")
inp("agp_B", "情境 B：同上", "%", 0.10, 0.15, 0.25, "Assumed", "同上；基準＝FY2032 約七分之一總預訂額經 AI 代理", "", "0%")
inp("agp_C", "情境 C：同上", "%", 0.15, 0.25, 0.40, "Assumed", "同上；C＝代理成為主要旅遊搜尋與比價入口", "", "0%")
inp("agu_A", "情境 A：AI 代理總預訂額中屬新增需求的比例（其餘為由直接通路或付費搜尋移轉）", "%", 0.15, 0.30, 0.45, "Assumed", "Priceline、Agoda 的 AI 助理使用者轉換率約為兩倍（Interested-party）；代理把長尾住宿與連結行程（機票＋住宿）帶給新旅客", "受益端：Booking 成為代理的後端（庫存、評論、會員價、支付）", "0%")
inp("agu_B", "情境 B：同上", "%", 0.05, 0.15, 0.30, "Assumed", "同上；基準", "", "0%")
inp("agu_C", "情境 C：同上", "%", 0.0, 0.05, 0.15, "Assumed", "同上；C＝代理主要是把既有訂房搬到模型商介面", "", "0%")
inp("agc_A", "情境 A：AI 代理總預訂額上的抽成流失比例（代理方分潤、比價壓價、飯店直訂）", "%", 0.0, 0.10, 0.25, "Assumed", "Google AI Mode 夥伴同時有 Marriott、Hilton、IHG 等直訂連鎖；是否向夥伴收費未揭露（Interested-party，Skift）", "侵蝕端：代理繞過 Booking 的搜尋入口、壓低抽成", "0%")
inp("agc_B", "情境 B：同上", "%", 0.10, 0.25, 0.45, "Assumed", "同上；基準＝四分之一抽成流失（付費轉介分潤＋部分轉飯店直訂）", "", "0%")
inp("agc_C", "情境 C：同上", "%", 0.25, 0.45, 0.60, "Assumed", "同上；C＝代理掌握比價與結帳、對 OTA 收高額通路費或直接導向飯店", "", "0%")

sec("C. 成本：行銷與銷售及其他費用占總預訂額、固定費用（人事＋一般及行政＋資訊科技）占營收")
inp("ftc_ga", "FTC 案認列於一般及行政費用的損失（Q3 2026，一次性）", "百萬美元", None, 100, None, "Verified", sg("ftc_liab")[5], "計算 FY2026E 固定費用率與 Q4 季節性時剔除", "#,##0")
inp("mk32", "行銷費用占總預訂額 FY2032（由 FY2026E 線性）", "%", 0.040, 0.046, 0.052, "Assumed", f"FY2024 4.40%、FY2025 4.40%、9M 2026 {MKR9:.2%}、Q3 2026 4.8%（上年 4.7%）：聯盟行銷成長較快、SEO 下降（Verified，10-Q）", "直接通路占比約五成五、與上年相近（Interested-party）；付費搜尋（主要是 Google）仍是最大通路", "0.00%")
inp("so32", "銷售及其他費用占總預訂額 FY2032（由 FY2026E 線性）", "%", 0.017, 0.019, 0.021, "Assumed", f"FY2024 1.88%、FY2025 1.86%、9M 2026 {SOR9:.2%}（Hist、Q 頁 Derived）；商家模式交易成本隨商家占比上升", "支付處理、客服、詐欺與退款", "0.00%")
inp("fx32", "固定費用（人事＋一般及行政＋資訊科技）占營收 FY2032（由 FY2026E 線性；以代理效果前營收計）", "%", 0.145, 0.165, 0.185, "Assumed", "FY2023 25.2%、FY2024 21.7%、FY2025 19.2%、9M 2026 約 18.1%（剔除 FTC；Hist、Q 頁 Derived）；轉型計畫壓低固定費用", "", "0.0%")
inp("sbc_pct", "股份基礎薪酬占營收（近四季；DCF 計為費用）", "%", None, f"=Q!N{Qr['sbc']}/(Q!N{Qr['rev']}-Q!N{Qr['rftc']})", None, "Derived", "Q 頁近四季（營收剔除 FTC 減項）", "營業利益已含（GAAP）；低於 15%，G13 延伸期收斂不適用；Recon 頁另列加回讀數", "0.00%")
inp("da_pct", "折舊與攤銷占營收（近四季，剔除 FTC）", "%", 0.018, f"=Q!N{Qr['da']}/(Q!N{Qr['rev']}-Q!N{Qr['rftc']})", 0.028, "Derived", "Q 頁近四季", "持平", "0.00%")
inp("cx_pct", "資本支出占營收", "%", 0.008, 0.012, 0.018, "Assumed", "FY2024 1.8%、FY2025 1.2%、9M 2026 1.1%（Hist、Q 頁）", "", "0.0%")

sec("E. 損益與現金流（比率參數基準＝持平於最近實績；G2 第 3 條）")
inp("y_cash", "現金收益率（EPS 用）", "%", 0.04, 0.05, 0.06, "Assumed", "利息及股利收入 Q3 2026 221 x 4 ÷ 現金 15,814＝約 5.6%；美國短期利率約 4%–4.5%、部分現金為歐元", "只進 EPS，不進 FCFF", "0.0%")
inp("fin_net", "營業外淨額（年；現金收益 − 債務 x 稅前負債成本；不預測匯兌與股權投資損益）", "百萬美元", None, "=@y_cash@*@cash_c@-(@rf@+@kd_sp@)*@debt0@", None, "Derived", "上列與 F 節", "只進損益與 EPS，不進 FCFF；實際利息費用 Q3 2026 年化約 1,244（含稅務應計利息）", "#,##0")
inp("tax", "稅率", "%", 0.17, 0.21, 0.24, "Assumed", "有效稅率 FY2023 21.7%、FY2024 19.3%、FY2025 20.9%、9M 2026 22.1%（Hist、Q 頁）；荷蘭創新盒 9%、法定 25.8%", "", "0.0%")
inp("wc_k", "營運資金增加占營收增量（負＝現金流入）", "%", -0.15, 0.0, 0.05, "Assumed", "商家模式下旅客先付款（遞延商家預訂 9M 2026 增 1,180）而應收也增加（+497）；FY2025 營運資金合計流入約 535（Q 頁現金流量）", "基準不計營運資金流入（保守）", "0%")
inp("div_n", "目標時點前、FY2026 年底之後的季度股利支付次數（支付日＝FY2026 年底後每隔三個月的月底：2027-03-31、06-30、09-30、12-31；支付日在目標時點當日或之前者計入）", "次", None, "=" + "+".join(f"IF(EDATE(@fye26@,{3*k})<=@tp_date@,1,0)" for k in range(1, 9)), None, "Derived", "季度支付日型態（2026-12-31 支付第四季股利，沿用同一季末月底型態；2027 年各季支付日公司尚未宣告，Assumed）；最多算到 FY2026 年底後兩年", "每次金額＝每股股利（年）÷ 4＝0.42", "0")
inp("dps0", "每股股利（年；2026 年每季 0.42）", "美元", None, 1.68, None, "Verified", FN.SRC["xbrl"] + "（XBRL CommonStockDividendsPerShareDeclared：2026 Q1–Q3 各 0.42）", "收支關卡的股利項＝每股股利 x 流通股數；不預測調升與買回", "0.00")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（美國 10 年期公債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）；工作單指定 2026-12-18 4.98%", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）")
inp("beta_ss", "β 原始值（StockAnalysis 5 年）", "倍", None, sg("beta_ss")[1], None, "Verified", sg("beta_ss")[5] + "（" + sg("beta_ss")[3] + "）", "", "0.00")
inp("beta_yh", "β 原始值（Yahoo Finance 5 年月報酬）", "倍", None, sg("beta_yh")[1], None, "Verified", sg("beta_yh")[5] + "（頁面快照 " + sg("beta_yh")[3] + "）", "", "0.00")
inp("beta", "β（兩來源各自 Blume 調整後平均＝0.67 x 原始＋0.33；低／高＝∓0.30）", "倍", 0.791, "=AVERAGE(0.67*@beta_ss@+0.33,0.67*@beta_yh@+0.33)", 1.391, "Derived", "上列兩來源；區間對齊 docs/plan/自算產業β_20261105.md 的 ∓0.3 規則", "", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.0, 0.005, 0.015, "Assumed", "Booking 信用評等 A-／A3 級；長天期歐元債票面多在 3%–4.5%（美元換算後約等於美國公債＋0.5%）", "稅前負債成本＝rf＋利差", "0.0%")
inp("g_tv", "永續成長率（美元名目）", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 規格第 3 節預設 3%（2–4%）", "", "0.0%")
inp("rm_ps", "相對倍數 PS 讀數（歷史相對 PS 中位）", "倍", None, RMG["ps_reading"], None, "Derived", "software_ai/data/relmult_hist/out/booking.json：ps_reading（窗口 20 季，同業 3 家）", "", "0.000")
inp("rm_psgh", "相對倍數 PSG 歷史中位（未乘成長比）", "倍", None, RMG["psg_stats"]["median"], None, "Derived", "同上：psg_stats.median", "", "0.000")
for k_, lab_ in (("pfg_bkng", "Booking FY2027E"), ("pfg_expe", "Expedia FY2027E"), ("pfg_abnb", "Airbnb FY2027E"), ("pfg_tcom", "Trip.com FY2027E")):
    inp(k_, f"前瞻營收年增（共識）：{lab_}（曆年）", "%", None, sg(k_)[1], None, "Interested-party", sg(k_)[5] + "：" + sg(k_)[4], "賣方預估；同業三家用於基準 PSG 成長比的分母；Booking 自己的共識年增只用於敏感度對照", "0.0%")
inp("rm_pgf", "同業中位前瞻營收年增（FY2027E；三家皆曆年制）", "%", None, "=MEDIAN(@pfg_expe@,@pfg_abnb@,@pfg_tcom@)", None, "Derived", "上列 StockAnalysis forecast 頁共識", "v0.2 起為基準 PSG 成長比的分母（分子＝模型情境 B、剔除 FTC）", "0.0%")
_fwd = (RMG["ps_reading"] * RMG["psg_stats"]["median"] * sg("pfg_bkng")[1] / sorted([sg(k)[1] for k in ("pfg_expe", "pfg_abnb", "pfg_tcom")])[1]) ** 0.5
_GRv = RMG["growth_ratio"]
# 剔除 FTC 一次性減項的 TTM 成長比（只列敏感度；分子分母同為 TTM）：本公司 TTM 營收加回 900
_ttm_now = sum(QD["rev"][4:8]); _ttm_prev = sum(QD["rev"][0:4])
_g_ex = (_ttm_now - QD["rftc"][7]) / _ttm_prev - 1
_exftc = (RMG["ps_reading"] * RMG["psg_stats"]["median"] * _g_ex / _GRv["peer_median_g"]) ** 0.5
# v0.2（2026-12-24；規格第 5 節第 3、4 條）：
#   成長比改為兩邊同為 FY2027E（NTM 優先），本公司取模型情境 B（與 DCF 同一個成長率）、FY2026E 基期加回 FTC 一次性減項；
#   舊式分子是含 FTC −900 的 TTM 年增 8.1%，把一次性減項當成成長放慢。相對倍數再夾在近 20 季相對 P/S 的最低與最高之間。
inp("rm_pslo", "相對倍數下界：近 20 季相對 P/S 最低", "倍", None, RMG["ps_stats"]["min"], None, "Derived", "software_ai/data/relmult_hist/out/booking.json：ps_stats.min", "規格第 5 節第 3 條", "0.000")
inp("rm_pshi", "相對倍數上界：近 20 季相對 P/S 最高", "倍", None, RMG["ps_stats"]["max"], None, "Derived", "software_ai/data/relmult_hist/out/booking.json：ps_stats.max", "規格第 5 節第 3 條", "0.000")
inp("g_own27", "本公司 FY2027E 營收年增（情境 B；FY2026E 基期加回 FTC 一次性減項）", "%", None, "=PL!G{REVB}/(PL!F{REVB}-PL!F{FTCB})-1", None, "Derived", "PL 頁情境 B；FTC 減項 −900：Q3 2026 新聞稿", "與 DCF 用同一個成長率", "0.0%")
inp("rel_raw", "相對倍數（未夾歷史區間）＝√（PS 讀數 x PSG 歷史中位 x 本公司 FY2027E 年增 ÷ 同業中位 FY2027E 年增）", "倍", None, "=SQRT(@rm_ps@*@rm_psgh@*@g_own27@/@rm_pgf@)", None, "Derived", "規格 docs/plan/歷史相對倍數_PS與PSG.md 第 2、5 節", "", "0.000")
inp("rel_adj", "同業倍數相對調整：相對倍數（PS 讀數與前瞻 PSG 讀數幾何平均，夾在近 20 季相對 P/S 最低至最高之間）", "倍", max(RMG["sens"]["low"], RMG["ps_stats"]["min"]), "=MAX(@rm_pslo@,MIN(@rm_pshi@,@rel_raw@))", min(RMG["sens"]["high"], RMG["ps_stats"]["max"]), "Derived",
    "software_ai/data/relmult_hist/out/booking.json；規格 docs/plan/歷史相對倍數_PS與PSG.md 第 5 節", f"低／高＝資料庫敏感度區間夾在歷史最低與最高內；其他讀法列 Sens：近四季成長含 FTC {RMG['geo_base']:.3f}、近四季成長剔除 FTC {_exftc:.3f}、共識成長 {_fwd:.3f}", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（低案：資料庫最近一季中位）", "倍", _dbm, _pb, None, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；低案改取資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；預設、可撤回", "三情境企業價值皆為正時不影響數值", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("g_q4rn", "公司指引：Q4 2026 間夜數年增（1%–3%，取中點）", "%", None, sg("g_q4rn")[1], None, "Interested-party", sg("g_q4rn")[5], "只作對照，不進模型", "0%")
inp("g_q4gb", "公司指引：Q4 2026 總預訂額年增（2%–4%，取中點）", "%", None, sg("g_q4gb")[1], None, "Interested-party", sg("g_q4gb")[5], "只作對照，不進模型", "0%")
inp("g_q4rev", "公司指引：Q4 2026 調整後營收年增（0%–2%，取中點）", "%", None, sg("g_q4rev")[1], None, "Interested-party", sg("g_q4rev")[5], "只作對照，不進模型", "0%")
inp("cons_tp", "市場共識目標價", "美元", None, sg("cons_tp")[1], None, "Interested-party", sg("cons_tp")[5] + "：" + sg("cons_tp")[4], "來源誘因：賣方預估；只作對照，不進模型", "0.00")
inp("cons_rev26", "市場共識 FY2026 營收", "百萬美元", None, sg("cons_rev26")[1], None, "Interested-party", sg("cons_rev26")[5], "只作對照", "#,##0")
inp("cons_rev27", "市場共識 FY2027 營收", "百萬美元", None, sg("cons_rev27")[1], None, "Interested-party", sg("cons_rev27")[5], "只作對照", "#,##0")
inp("cons_eps27", "市場共識 FY2027 EPS（非 GAAP）", "美元", None, sg("cons_eps27")[1], None, "Interested-party", sg("cons_eps27")[5], "非 GAAP，口徑與模型（GAAP）不同；只作對照", "0.00")

NAMES_SCN = {"agp_A", "agp_B", "agp_C", "agu_A", "agu_B", "agu_C", "agc_A", "agc_B", "agc_C", "tpw_A", "tpw_B", "tpw_C"}
SENS_SKIP = set()
SENS_NOMODEL = {"cons_tp", "cons_rev26", "cons_rev27", "cons_eps27", "g_q4rn", "g_q4gb", "g_q4rev", "rm_ps", "rm_psgh", "beta_ss", "beta_yh",
                "pfg_bkng", "pfg_expe", "pfg_abnb", "pfg_tcom", "rm_pgf", "rm_pslo", "rm_pshi", "g_own27", "rel_raw"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_booking.py（寫出 data/facts_booking.csv）、data/research_booking.md；輸入值由 data/inputs/in.csv 擁有。金額百萬美元（US GAAP），會計年度＝曆年；股數為一拆二十五後。Tokenomics：不適用（見 README）。", None)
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
    if not isinstance(v, str): return v
    return re.sub(r"@(\w+)@", lambda m: f"E{INR[m.group(1)]}", v)


IN_LAST = 0
r = 4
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
for k, lab, unit, kA, kB, kC, fm in (("scn_agp", "AI 代理帶來的總預訂額占比 FY2032", "%", "agp_A", "agp_B", "agp_C", "0%"),
                                      ("scn_agu", "AI 代理總預訂額中屬新增需求的比例", "%", "agu_A", "agu_B", "agu_C", "0%"),
                                      ("scn_agc", "AI 代理總預訂額上的抽成流失比例", "%", "agc_A", "agc_B", "agc_C", "0%"),
                                      ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在 AI 代理的占比、新增需求比例與抽成流失比例分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14; IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁：合併季度
# =====================================================================================
Q = S["Q"]
put(Q, "A1", "Q — 歷史事實（Booking 季度新聞稿，SEC 8-K 附件 99.1；10-Q／10-K；逐列來源。百萬美元，US GAAP；間夜數百萬、總預訂額為公司營運統計）", BOLD)
put(Q, "A2", "季別＝曆年季（Q4'24＝2024-12 季 … Q3'26＝2026-09 季）。L＝FY2025（Q1'25–Q4'25）、M＝Q1'26–Q3'26 實績、N＝近四季（Q4'25–Q3'26）、O＝Q4'26 預測（Seg 頁與 In 頁；行銷、銷售及其他費用＝Q4 總預訂額 x Q4'25 費用率 x（Q1'26–Q3'26 ÷ Q1'25–Q3'25 費用率）；"
         "固定費用＝Q4 營收 x Q4'25 比率 x（同上比率變化，剔除 FTC 案）；折舊、轉型成本與股份薪酬＝Q1'26–Q3'26 平均）、P＝FY2026E（M＋O）。"
         "營業費用＝行銷＋銷售及其他＋人事＋一般及行政＋資訊科技＋折舊攤銷＋減損＋轉型成本；營業外淨額＝利息及股利收入 − 利息費用＋其他收入；自由現金流＝營業現金流 − 資本支出（同公司定義）。全文逐列見 data/facts_booking.csv。", None)
QH = ["鍵", "指標", "單位"] + [f"{q}（{e}）" for q, e in zip(FN.QS, FN.QEND)] + ["FY2025", "Q1'26–Q3'26", "近四季", "Q4'26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}   # D..K
cD, cE, cF, cG, cH, cI, cJ, cK = (L(4 + i) for i in range(8))
QLAB2 = {"gb": "總預訂額（＝商家＋代理；Derived）", "fixed": "固定費用（＝人事＋一般及行政＋資訊科技；Derived）",
         "opx": "營業費用合計（Derived）", "nonop": "營業外淨額（＝利息及股利收入 − 利息費用＋其他收入；Derived）",
         "pbt": "稅前利益（＝營業利益＋營業外淨額；Derived）", "fcf": "自由現金流（＝營業現金流 − 資本支出；Derived，同公司定義）"}
DERQ = {"gb": lambda c: f"={c}{QROW['gbm']}+{c}{QROW['gba']}", "fixed": lambda c: f"={c}{QROW['pers']}+{c}{QROW['ga']}+{c}{QROW['it']}",
        "opx": lambda c: f"={c}{QROW['mkt']}+{c}{QROW['so']}+{c}{QROW['fixed']}+{c}{QROW['da']}+{c}{QROW['imp']}+{c}{QROW['trf']}",
        "nonop": lambda c: f"={c}{QROW['intinc']}-{c}{QROW['intexp']}+{c}{QROW['oth']}", "pbt": lambda c: f"={c}{QROW['oi']}+{c}{QROW['nonop']}",
        "fcf": lambda c: f"={c}{QROW['ocf']}-{c}{QROW['capex']}"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k)); put(Q, f"C{rr}", "百萬間夜" if k == "rn" else "百萬美元")
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            put(Q, f"{QC[q]}{rr}", v, BLUE, None, "#,##0.0")
    else:
        for q in FN.QS:
            put(Q, f"{QC[q]}{rr}", DERQ[k](QC[q]), None, None, "#,##0.0")
    put(Q, f"L{rr}", f"=SUM({cE}{rr}:{cH}{rr})", None, None, "#,##0.0")
    put(Q, f"M{rr}", f"=SUM({cI}{rr}:{cK}{rr})", None, None, "#,##0.0")
    put(Q, f"N{rr}", f"=SUM({cH}{rr}:{cK}{rr})", None, None, "#,##0.0")
    put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0.0")
    tag = "Derived" if k in DERQ else "Verified"
    put(Q, f"Q{rr}", tag)
    put(Q, f"R{rr}", "由上列 Derived" if tag == "Derived" else ("10-Q／10-K 管理層討論（Q4＝全年 − 前九個月）" if k in ("rn", "gbm", "gba") else "Booking 季度新聞稿（各季取三個月欄；網址見 facts_booking.csv）；現金流量為累計差"))
O_ = lambda k: f"O{QROW[k]}"
QSR = QROW["div"] + 3
put(Q, f"A{QSR}", "單點事實（facts_booking.py 的 SINGLE；數值＝D 欄）", BOLD)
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
# Hist 頁：年度歷史（FY2023–FY2025）
# =====================================================================================
HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2023–FY2025；曆年；百萬美元，US GAAP；間夜數與總預訂額為公司營運統計）。取自 10-K FY2025（三年損益）與 10-K FY2024（FY2023 總預訂額）、Q4 2024 新聞稿（FY2023 間夜）", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬間夜" if k == "y_rn" else "百萬美元")
    for j, v in enumerate(vals):
        put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0.0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", "Booking 10-K FY2025、FY2024（SEC）；Q4 2024 新聞稿")
    rr += 1
put(HS, "H3", "來源誘因", BOLD, HDR)
for k, lab, fn, fm in (("y_gb", "總預訂額（＝商家＋代理；Derived）", lambda c: f"={c}{HR_['y_gbm']}+{c}{HR_['y_gba']}", "#,##0.0"),
                       ("y_fixed", "固定費用（＝人事＋一般及行政＋資訊科技；Derived）", lambda c: f"={c}{HR_['y_pers']}+{c}{HR_['y_ga']}+{c}{HR_['y_it']}", "#,##0.0"),
                       ("y_opx", "營業費用合計（Derived）", lambda c: f"={c}{HR_['y_mkt']}+{c}{HR_['y_so']}+{c}{HR_['y_pers']}+{c}{HR_['y_ga']}+{c}{HR_['y_it']}+{c}{HR_['y_da']}+{c}{HR_['y_imp']}", "#,##0.0"),
                       ("y_nonop", "營業外淨額（＝利息及股利收入 − 利息費用＋其他收入；Derived）", lambda c: f"={c}{HR_['y_intinc']}-{c}{HR_['y_intexp']}+{c}{HR_['y_oth']}", "#,##0.0"),
                       ("y_pbt", "稅前利益（＝營業利益＋營業外淨額；Derived）", lambda c: f"={c}{HR_['y_oi']}+{c}{HR_['y_nonop']}", "#,##0.0"),
                       ("y_fcf", "自由現金流（＝營業現金流 − 資本支出；Derived）", lambda c: f"={c}{HR_['y_ocf']}-{c}{HR_['y_capex']}", "#,##0.0"),
                       ("y_adr", "每間夜總預訂額（美元；Derived）", lambda c: f"={c}{HR_['y_gb']}/{c}{HR_['y_rn']}", "0.00"),
                       ("y_msh", "商家總預訂額占比（Derived）", lambda c: f"={c}{HR_['y_gbm']}/{c}{HR_['y_gb']}", "0.0%"),
                       ("y_tm", "商家抽成率（商家營收 ÷ 商家總預訂額；Derived）", lambda c: f"={c}{HR_['y_rmer']}/{c}{HR_['y_gbm']}", "0.00%"),
                       ("y_ta", "代理抽成率（代理營收 ÷ 代理總預訂額；Derived）", lambda c: f"={c}{HR_['y_ragc']}/{c}{HR_['y_gba']}", "0.00%"),
                       ("y_mkr", "行銷費用占總預訂額（Derived）", lambda c: f"={c}{HR_['y_mkt']}/{c}{HR_['y_gb']}", "0.00%"),
                       ("y_sor", "銷售及其他費用占總預訂額（Derived）", lambda c: f"={c}{HR_['y_so']}/{c}{HR_['y_gb']}", "0.00%"),
                       ("y_fxr", "固定費用占營收（Derived）", lambda c: f"={c}{HR_['y_fixed']}/{c}{HR_['y_rev']}", "0.0%"),
                       ("y_om", "營業利益率（Derived）", lambda c: f"={c}{HR_['y_oi']}/{c}{HR_['y_rev']}", "0.0%"),
                       ("y_etr", "有效稅率（Derived）", lambda c: f"={c}{HR_['y_tax']}/{c}{HR_['y_pbt']}", "0.0%")):
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "%" if fm.endswith("%") else ("美元" if k == "y_adr" else "百萬美元"))
    for c in "CDE":
        put(HS, f"{c}{rr}", fn(c), None, None, fm)
    put(HS, f"F{rr}", "Derived")
    rr += 1
put(HS, f"A{rr}", "檢查：營收 − 營業費用 − 營業利益（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_rev']}-{c}{HR_['y_opx']}-{c}{HR_['y_oi']}", None, None, "0.000")
HCHK1 = rr
rr += 1
put(HS, f"A{rr}", "檢查：FY2025 營收 − Q 頁四季加總")
put(HS, f"E{rr}", f"=E{HR_['y_rev']}-Q!L{QROW['rev']}", None, None, "0.000")
HCHK2 = rr
rr += 1
put(HS, f"A{rr}", "檢查：營收 − 商家 − 代理 − 廣告及其他（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_rev']}-{c}{HR_['y_rmer']}-{c}{HR_['y_ragc']}-{c}{HR_['y_radv']}", None, None, "0.000")
HCHK3 = rr
rr += 1
put(HS, f"A{rr}", "檢查：稅前利益 − 所得稅 − 淨利（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_pbt']}-{c}{HR_['y_tax']}-{c}{HR_['y_ni']}", None, None, "0.000")
HCHK4 = rr
HS.column_dimensions["A"].width = 56

# =====================================================================================
# Seg 頁：營收類別與營運統計（季度實績）與 Q4'26E
# =====================================================================================
SE_ = S["Seg"]
SEGK = ["rn", "gbm", "gba", "mer", "agc", "adv", "ftc", "srev"]
SGR = {k: 4 + i for i, k in enumerate(SEGK)}
SEGQ = {"rn": "rn", "gbm": "gbm", "gba": "gba", "mer": "rmer", "agc": "ragc", "adv": "radv", "ftc": "rftc"}
HYK = {"rn": "y_rn", "gbm": "y_gbm", "gba": "y_gba", "mer": "y_rmer", "agc": "y_ragc", "adv": "y_radv"}
SEGLAB = {"rn": "間夜數（百萬）", "gbm": "商家總預訂額", "gba": "代理總預訂額", "mer": "商家營收", "agc": "代理營收", "adv": "廣告及其他營收", "ftc": "FTC 案營收減項（一次性）", "srev": "營收合計（類別合計）"}
put(SE_, "A1", "Seg — 營收類別（商家、代理、廣告及其他；百萬美元）與營運統計（間夜、商家／代理總預訂額）。C–J＝Q4'24–Q3'26 季度實績（引用 Q 頁），K＝FY2024（Hist 頁）、L＝FY2025、M＝Q1'26–Q3'26、N＝Q4'25÷Q3'25 季節性、O＝Q4'26E、P＝FY2026E", BOLD)
put(SE_, "A2", "Q4'26E 規則：各列＝Q3'26 x (Q4'25 ÷ Q3'25) x (1＋h_q4)（最新季 x 上年同期季節性，再依公司指引調整）；FTC 案減項 Q4＝0。Booking 只有一個報告部門；營收依公司揭露的三類（10-K 附註 2）拆分。")
SH = ["鍵", "項目"] + list(FN.QS) + ["FY2024", "FY2025", "Q1'26–Q3'26", "Q4÷Q3 季節性（2025）", "Q4'26E", "FY2026E", "標記", "來源"]
for j, h in enumerate(SH):
    put(SE_, f"{L(j+1)}3", h, BOLD, HDR)
RC = {q: L(3 + i) for i, q in enumerate(FN.QS)}   # C..J
for k in SEGK:
    rr = SGR[k]
    put(SE_, f"A{rr}", k); put(SE_, f"B{rr}", SEGLAB[k])
    if k != "srev":
        for q in FN.QS:
            put(SE_, f"{RC[q]}{rr}", f"=Q!{QC[q]}{QROW[SEGQ[k]]}", None, None, "#,##0.0")
        put(SE_, f"Q{rr}", "Verified"); put(SE_, f"R{rr}", "引用 Q 頁（Booking 季度新聞稿、10-Q／10-K）；FY2024 引用 Hist 頁")
        put(SE_, f"K{rr}", (f"=Hist!D{HR_[HYK[k]]}" if k in HYK else 0), None, None, "#,##0.0")
        if k == "ftc":
            put(SE_, f"O{rr}", 0, None, None, "#,##0.0")
        else:
            put(SE_, f"N{rr}", f"=G{rr}/F{rr}-1", None, None, "0.0%")
            put(SE_, f"O{rr}", f"=J{rr}*(1+N{rr})*(1+{I({'rn': 'h_q4rn', 'gbm': 'h_q4', 'gba': 'h_q4'}.get(k, 'h_q4rv'))})", None, None, "#,##0.0")
    else:
        for c in [RC[q] for q in FN.QS] + ["K", "O"]:
            put(SE_, f"{c}{rr}", f"={c}{SGR['mer']}+{c}{SGR['agc']}+{c}{SGR['adv']}+{c}{SGR['ftc']}", None, None, "#,##0.0")
        put(SE_, f"Q{rr}", "Derived")
    put(SE_, f"L{rr}", f"=SUM(D{rr}:G{rr})", None, None, "#,##0.0")
    put(SE_, f"M{rr}", f"=SUM(H{rr}:J{rr})", None, None, "#,##0.0")
    put(SE_, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0.0")
rr = SGR["srev"] + 2
SEGCHK = rr
put(SE_, f"A{rr}", "檢查：類別合計 − Q 頁合併營收（Q4'24–Q3'26 各季）")
for q in FN.QS:
    put(SE_, f"{RC[q]}{rr}", f"={RC[q]}{SGR['srev']}-Q!{QC[q]}{QROW['rev']}", None, None, "0.000")
rr += 1
SEG_EB_CHK = rr
put(SE_, f"A{rr}", "檢查：FY2024 類別合計 − Hist 頁 FY2024 營收；FY2025 類別合計 − Hist 頁 FY2025 營收")
put(SE_, f"K{rr}", f"=K{SGR['srev']}-Hist!D{HR_['y_rev']}", None, None, "0.000"); put(SE_, f"L{rr}", f"=L{SGR['srev']}-Hist!E{HR_['y_rev']}", None, None, "0.000")
SE_.column_dimensions["B"].width = 40
# Q 頁 Q4'26 預測（O 欄）
for k_, s_ in (("rn", "rn"), ("gbm", "gbm"), ("gba", "gba"), ("rmer", "mer"), ("ragc", "agc"), ("radv", "adv"), ("rftc", "ftc")):
    put(Q, O_(k_), f"=Seg!O{SGR[s_]}", None, None, "#,##0.0")
put(Q, O_("gb"), f"={O_('gbm')}+{O_('gba')}", None, None, "#,##0.0")
put(Q, O_("rev"), f"={O_('rmer')}+{O_('ragc')}+{O_('radv')}+{O_('rftc')}", None, None, "#,##0.0")
_seas = lambda k, base: (f"={O_(base)}*H{QROW[k]}/H{QROW[base]}*(M{QROW[k]}/M{QROW[base]})/(SUM(E{QROW[k]}:G{QROW[k]})/SUM(E{QROW[base]}:G{QROW[base]}))")
put(Q, O_("mkt"), _seas("mkt", "gb"), None, None, "#,##0.0")
put(Q, O_("so"), _seas("so", "gb"), None, None, "#,##0.0")
put(Q, O_("fixed"), f"={O_('rev')}*H{QROW['fixed']}/H{QROW['rev']}*((M{QROW['fixed']}-{I('ftc_ga')})/(M{QROW['rev']}-M{QROW['rftc']}))/(SUM(E{QROW['fixed']}:G{QROW['fixed']})/SUM(E{QROW['rev']}:G{QROW['rev']}))", None, None, "#,##0.0")
put(Q, O_("da"), f"=AVERAGE({cI}{QROW['da']}:{cK}{QROW['da']})", None, None, "#,##0.0")
put(Q, O_("imp"), 0, None, None, "#,##0.0")
put(Q, O_("trf"), f"=AVERAGE({cI}{QROW['trf']}:{cK}{QROW['trf']})", None, None, "#,##0.0")
put(Q, O_("opx"), f"={O_('mkt')}+{O_('so')}+{O_('fixed')}+{O_('da')}+{O_('imp')}+{O_('trf')}", None, None, "#,##0.0")
put(Q, O_("oi"), f"={O_('rev')}-{O_('opx')}", None, None, "#,##0.0")
put(Q, O_("nonop"), f"={I('fin_net')}/4", None, None, "#,##0.0")
put(Q, O_("pbt"), f"={O_('oi')}+{O_('nonop')}", None, None, "#,##0.0")
put(Q, O_("tax"), f"=MAX(0,{O_('pbt')})*{I('tax')}", None, None, "#,##0.0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "#,##0.0")
put(Q, O_("sbc"), f"=AVERAGE({cI}{QROW['sbc']}:{cK}{QROW['sbc']})", None, None, "#,##0.0")
put(Q, O_("capex"), f"={I('cx_pct')}*{O_('rev')}", None, None, "#,##0.0")
put(Q, O_("fcf"), f"={O_('ni')}+{O_('da')}+{O_('sbc')}-{O_('capex')}", None, None, "#,##0.0")
for k in ("pers", "ga", "it", "intexp", "intinc", "oth", "ocf", "buyb", "div"):
    Q[f"O{QROW[k]}"].value = None; Q[f"P{QROW[k]}"].value = None
put(Q, f"S{QROW['fcf']}", "Q4'26E 自由現金流＝淨利＋折舊攤銷＋股份薪酬 − 資本支出（不含營運資金變動；Q4 季節性營運資金流出未計）")

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 總預訂額與營收推導、損益（百萬美元；三情境 A／B／C；FY2023A–FY2025A 合併實績，FY2026E＝前三季實績＋第四季預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組：總預訂額＝間夜數 x 每間夜總預訂額 x (1＋AI 代理占比增量 x 新增需求比例)；AI 代理占比由 FY2026E 線性走到情境的 FY2032 值。"
             "商家營收＝商家總預訂額 x 商家抽成率 x (1 − 代理占比增量 x 抽成流失比例)；代理營收同理；廣告及其他另依年增推。"
             "行銷、銷售及其他費用＝總預訂額 x 費用率；固定費用＝代理效果前營收 x 費用率（費用率由 FY2026E 實績線性走到 FY2032 輸入值）。"
             "AI 淨效果（營收）＝代理帶來的新增總預訂額 x 抽成率 − 代理總預訂額 x 抽成率 x 流失比例；營業利益層再扣新增總預訂額的行銷與交易成本。", None)
HRW = 4
put(PL, f"A{HRW}", "項目", BOLD, HDR); put(PL, f"B{HRW}", "單位", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{HRW}", y, BOLD, HDR)
TR, CR = 5, 6
put(PL, f"A{TR}", "年度序號 t（FY2026＝0）"); put(PL, f"B{TR}", "序號")
put(PL, f"A{CR}", "收斂比例（FY2027＝0，FY2032＝1）"); put(PL, f"B{CR}", "比例")
for j in range(10):
    put(PL, f"{CL[j]}{TR}", j - 3)
    put(PL, f"{CL[j]}{CR}", f"=MAX(0,{CL[j]}{TR}-1)/5", None, None, "0.000")


def path(a, b, col, row=CR):
    return f"({I(a)}+({I(b)}-{I(a)})*{col}${row})"


BLOCK = ["rn", "adr", "gb_b", "ag_s", "ag_d", "gb", "ag_gb", "msh", "gbm", "gba", "tm", "ta", "mer", "agc", "adv", "ftc", "rev", "take", "chk_seg", "chk_gb",
         "mkr", "mkt", "sor", "so", "fxr", "fxc", "da", "oth_op", "opx", "oi", "om", "ebit", "sbc", "capex",
         "ai_gain", "ai_cede", "ai_rev", "ai_net", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {"rn": ("間夜數", "百萬間夜"), "adr": ("每間夜總預訂額（含機票、租車；類平均房價）", "美元"), "gb_b": ("基準總預訂額（AI 代理增量之前）", "百萬美元"),
         "ag_s": ("AI 代理帶來的總預訂額占比", "%"), "ag_d": ("AI 代理占比相對 FY2026E 的增量", "%"), "gb": ("總預訂額（gross bookings）", "百萬美元"),
         "ag_gb": ("其中經 AI 代理成交的總預訂額", "百萬美元"), "msh": ("商家總預訂額占比", "%"), "gbm": ("商家總預訂額", "百萬美元"), "gba": ("代理總預訂額", "百萬美元"),
         "tm": ("商家抽成率（代理效果前）", "%"), "ta": ("代理抽成率（代理效果前）", "%"), "mer": ("商家營收", "百萬美元"), "agc": ("代理營收", "百萬美元"),
         "adv": ("廣告及其他營收", "百萬美元"), "ftc": ("FTC 案營收減項（一次性）", "百萬美元"), "rev": ("營收合計", "百萬美元"),
         "take": ("整體抽成率（商家＋代理營收 ÷ 總預訂額）", "%"), "chk_seg": ("檢查：類別合計 − 營收合計", "百萬美元"),
         "chk_gb": ("檢查：總預訂額 − 基準總預訂額 x (1＋占比增量 x 新增需求比例)", "百萬美元"), "mkr": ("行銷費用占總預訂額", "%"), "mkt": ("行銷費用", "百萬美元"),
         "sor": ("銷售及其他費用占總預訂額", "%"), "so": ("銷售及其他費用（交易成本）", "百萬美元"), "fxr": ("固定費用占營收（FY2026E 剔除 FTC；預測年以代理效果前營收計）", "%"),
         "fxc": ("固定費用（人事＋一般及行政＋資訊科技）", "百萬美元"), "da": ("折舊與攤銷", "百萬美元"), "oth_op": ("減損與轉型計畫成本", "百萬美元"),
         "opx": ("營業費用合計", "百萬美元"), "oi": ("營業利益（US GAAP；含股份薪酬）", "百萬美元"), "om": ("營業利益率", "%"),
         "ebit": ("EBIT（DCF 用＝營業利益；股份薪酬計為費用）", "百萬美元"), "sbc": ("股份基礎薪酬（營業利益內含；加回對照用）", "百萬美元"), "capex": ("資本支出", "百萬美元"),
         "ai_gain": ("AI 代理帶來的新增總預訂額的抽成營收（受益）", "百萬美元"), "ai_cede": ("AI 代理總預訂額上流失的抽成營收（侵蝕）", "百萬美元"),
         "ai_rev": ("AI 淨效果（營收層：受益 − 侵蝕）", "百萬美元"), "ai_net": ("AI 淨效果（營業利益層：營收淨效果 − 新增總預訂額的行銷與交易成本）", "百萬美元"),
         "nonop": ("營業外淨額（實績年含歐元債匯兌與股權投資損益；預測年＝In 頁 fin_net）", "百萬美元"), "pbt": ("稅前利益", "百萬美元"),
         "tax": ("所得稅", "百萬美元"), "ni": ("稅後淨利", "百萬美元"), "eps": ("EPS（淨利 ÷ 評價日股數，美元／股；不預測買回）", "美元")}
PCT = {"ag_s", "ag_d", "msh", "tm", "ta", "take", "mkr", "sor", "fxr", "om"}
PCT2 = {"tm", "ta", "take", "mkr", "sor"}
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
HY = lambda c, k: f"Hist!{c}{HR_[k]}"
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        if j < 3:
            hc = "CDE"[j]
            for k_, hk in (("rn", "y_rn"), ("gb_b", "y_gb"), ("gb", "y_gb"), ("gbm", "y_gbm"), ("gba", "y_gba"), ("mer", "y_rmer"), ("agc", "y_ragc"), ("adv", "y_radv"),
                           ("mkt", "y_mkt"), ("so", "y_so"), ("fxc", "y_fixed"), ("da", "y_da"), ("oth_op", "y_imp"), ("sbc", "y_sbc"), ("capex", "y_capex"), ("nonop", "y_nonop"), ("tax", "y_tax")):
                f[k_] = f"={HY(hc, hk)}"
            f["ftc"] = 0
            f["fxr"] = f"={c}{R['fxc']}/{c}{R['rev']}"
        elif j == 3:
            for k_, qk in (("rn", "rn"), ("gb_b", "gb"), ("gb", "gb"), ("gbm", "gbm"), ("gba", "gba"), ("mer", "rmer"), ("agc", "ragc"), ("adv", "radv"), ("ftc", "rftc"),
                           ("mkt", "mkt"), ("so", "so"), ("fxc", "fixed"), ("da", "da"), ("sbc", "sbc"), ("capex", "capex"), ("nonop", "nonop"), ("tax", "tax")):
                f[k_] = f"=Q!P{QROW[qk]}"
            f["oth_op"] = f"=Q!P{QROW['imp']}+Q!P{QROW['trf']}"
            f["ag_s"] = f"={I('ag26')}"; f["ag_d"] = 0
            f["fxr"] = f"=({c}{R['fxc']}-{I('ftc_ga')})/({c}{R['rev']}-{c}{R['ftc']})"
        else:
            lin = lambda key, x32: f"=$F{R[key]}+({I(x32)}-$F{R[key]})*{c}${TR}/6"
            f["rn"] = f"={p}{R['rn']}*(1+{path('g_rn27', 'g_rn32', c)})"
            f["adr"] = f"={p}{R['adr']}*(1+{path('g_ad27', 'g_ad32', c)})"
            f["gb_b"] = f"={c}{R['rn']}*{c}{R['adr']}"
            f["ag_s"] = f"={I('ag26')}+({scn(s, 'agp')}-{I('ag26')})*{c}${TR}/6"
            f["ag_d"] = f"={c}{R['ag_s']}-{I('ag26')}"
            f["gb"] = f"={c}{R['gb_b']}*(1+{c}{R['ag_d']}*{scn(s, 'agu')})"
            f["msh"] = lin("msh", "ms32")
            f["gbm"] = f"={c}{R['gb']}*{c}{R['msh']}"
            f["gba"] = f"={c}{R['gb']}-{c}{R['gbm']}"
            f["tm"] = lin("tm", "tm32"); f["ta"] = lin("ta", "ta32")
            f["mer"] = f"={c}{R['gbm']}*{c}{R['tm']}*(1-{c}{R['ag_d']}*{scn(s, 'agc')})"
            f["agc"] = f"={c}{R['gba']}*{c}{R['ta']}*(1-{c}{R['ag_d']}*{scn(s, 'agc')})"
            f["adv"] = f"={p}{R['adv']}*(1+{path('g_adv27', 'g_adv32', c)})"
            f["ftc"] = 0
            f["mkr"] = lin("mkr", "mk32"); f["mkt"] = f"={c}{R['gb']}*{c}{R['mkr']}"
            f["sor"] = lin("sor", "so32"); f["so"] = f"={c}{R['gb']}*{c}{R['sor']}"
            f["fxr"] = lin("fxr", "fx32"); f["fxc"] = f"=({c}{R['rev']}-{c}{R['ai_rev']})*{c}{R['fxr']}"
            f["da"] = f"={I('da_pct')}*{c}{R['rev']}"
            f["oth_op"] = 0
            f["sbc"] = f"={I('sbc_pct')}*{c}{R['rev']}"
            f["capex"] = f"={I('cx_pct')}*{c}{R['rev']}"
            f["ai_gain"] = f"=({c}{R['gb']}-{c}{R['gb_b']})*({c}{R['msh']}*{c}{R['tm']}+(1-{c}{R['msh']})*{c}{R['ta']})"
            f["ai_cede"] = f"={c}{R['gb']}*({c}{R['msh']}*{c}{R['tm']}+(1-{c}{R['msh']})*{c}{R['ta']})*{c}{R['ag_d']}*{scn(s, 'agc')}"
            f["ai_rev"] = f"={c}{R['ai_gain']}-{c}{R['ai_cede']}"
            f["ai_net"] = f"={c}{R['ai_rev']}-({c}{R['gb']}-{c}{R['gb_b']})*({c}{R['mkr']}+{c}{R['sor']})"
            f["nonop"] = f"={I('fin_net')}"
            f["tax"] = f"=MAX(0,{c}{R['pbt']})*{I('tax')}"
        if j <= 3:
            f["adr"] = f"={c}{R['gb']}/{c}{R['rn']}"
            f["msh"] = f"={c}{R['gbm']}/{c}{R['gb']}"
            f["tm"] = f"={c}{R['mer']}/{c}{R['gbm']}"
            f["ta"] = f"={c}{R['agc']}/{c}{R['gba']}"
            f["mkr"] = f"={c}{R['mkt']}/{c}{R['gb']}"
            f["sor"] = f"={c}{R['so']}/{c}{R['gb']}"
        if j >= 3:
            f["ag_gb"] = f"={c}{R['gb']}*{c}{R['ag_s']}"
            f["eps"] = f"={c}{R['ni']}/{I('sh_val')}"
        if j >= 1:
            f["chk_seg"] = f"={c}{R['mer']}+{c}{R['agc']}+{c}{R['adv']}+{c}{R['ftc']}-{c}{R['rev']}"
            f["chk_gb"] = (f"={c}{R['gb']}-{c}{R['gb_b']}*(1+{c}{R['ag_d']}*{scn(s, 'agu')})" if j >= 4 else f"={c}{R['gb']}-{c}{R['gb_b']}")
        f["rev"] = f"={c}{R['mer']}+{c}{R['agc']}+{c}{R['adv']}+{c}{R['ftc']}"
        f["take"] = f"=({c}{R['mer']}+{c}{R['agc']})/{c}{R['gb']}"
        f["opx"] = f"={c}{R['mkt']}+{c}{R['so']}+{c}{R['fxc']}+{c}{R['da']}+{c}{R['oth_op']}"
        f["oi"] = f"={c}{R['rev']}-{c}{R['opx']}"
        f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        f["ebit"] = f"={c}{R['oi']}"
        f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"
        f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = ("0.00%" if k in PCT2 else "0.0%") if k in PCT else ("0.00" if k in ("eps", "adr") else "#,##0.0")
REVB = PR["B"]["rev"]
for row_ in IN.iter_rows(min_row=4, max_row=IN_LAST, min_col=5, max_col=5):   # In 頁引用 PL 列號的公式，待 PL 排定後填入
    c_ = row_[0]
    if isinstance(c_.value, str) and "{REVB}" in c_.value:
        c_.value = c_.value.replace("{REVB}", str(REVB)).replace("{FTCB}", str(PR["B"]["ftc"]))

# 標準損益表（情境 B）
row = STD0
put(PL, f"A{row}", "標準損益表（情境 B；US GAAP 合併，百萬美元，EPS 美元／股）", BOLD, HDR)
row += 1
put(PL, f"A{row}", "項目", BOLD, HDR)
for j, y in enumerate(YRS):
    put(PL, f"{CL[j]}{row}", y, BOLD, HDR)
STDH = row
row += 1
RB = PR["B"]
IX = {}
std_def = [("rev", "營收", "百萬美元", lambda c, j: f"={c}{RB['rev']}"), ("yoy", "營收年增率", "%", lambda c, j: (f"={c}{{rev}}/{CL[j-1]}{{rev}}-1" if j > 0 else None)),
           ("cogs", "營業成本（本公司無營收成本科目；以銷售及其他費用〔支付處理、客服等交易成本〕列示）", "百萬美元", lambda c, j: f"={c}{RB['so']}"), ("gp", "毛利（營收 − 銷售及其他費用）", "百萬美元", lambda c, j: f"={c}{RB['rev']}-{c}{RB['so']}"), ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
           ("opx", "營業費用（行銷、人事、一般及行政、資訊科技、折舊攤銷、減損與轉型成本）", "百萬美元", lambda c, j: f"={c}{RB['opx']}-{c}{RB['so']}"), ("oi", "營業利益", "百萬美元", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額）", "百萬美元", lambda c, j: f"={c}{RB['nonop']}"), ("pti", "稅前利益", "百萬美元", lambda c, j: f"={c}{RB['pbt']}"),
           ("tax", "所得稅", "百萬美元", lambda c, j: f"={c}{RB['tax']}"),
           ("ni", "稅後淨利（合計）", "百萬美元", lambda c, j: f"={c}{RB['ni']}"), ("nia", "稅後淨利（歸屬母公司）", "百萬美元", lambda c, j: f"={c}{RB['ni']}"),
           ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（淨利 ÷ 評價日股數，美元／股；FY2023A–FY2025A 未列，實績稀釋 EPS 見新聞稿）", "美元", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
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
             "r_niy": (f"=IF({CL[j-1]}{IX['ni']}<=0,\"N/M\",{c}{IX['ni']}/{CL[j-1]}{IX['ni']}-1)" if j else None)}[k]
        if v: put(PL, f"{c}{row}", v, None, None, "0.0%")
    row += 1
STD_NOTE = row
put(PL, f"A{row}", "標準損益表口徑：US GAAP 合併；Booking 無營收成本科目，營業成本列銷售及其他費用（交易成本）。實績年與 FY2026E 淨利含歐元債匯兌損益與股權投資損益，波動大，預測年不預測。FY2026E 營收含 FTC 案一次性減項 −900，所以表上 FY2027E 年增偏高；剔除後的年增見 In 頁 g_own27（約 7.3%）。EPS＝淨利 ÷ 評價日股數（不預測買回）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "類別對帳（三情境 × FY2024A–FY2032E；差額，百萬美元）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：類別合計 − 營收合計（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[1:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：總預訂額推導核對（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_gb']})" for c in CL[1:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；股份薪酬已計為費用、不加回；虧損年度不認列稅盾）", BOLD)
put(DC, "A2", "金額百萬美元。期中折現；FY2026 只計評價日（2026-09-30）之後的第四季 stub（Q 頁 O 欄：營業利益、折舊、資本支出）。FTC 案的 1,000 已在 Q3 損益認列、現金尚未支付，於股權橋視同債務扣除（stub 不含）。不預測匯兌與股權投資損益。NOPAT＝EBIT − MAX(0, EBIT) x 稅率（DCF 規格 v1.1）。收支關卡取全年 FCFF。", None)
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
    for k, lab in (("oi", "EBIT（營業利益；股份薪酬計為費用；不含利息與一次性收入）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) × 稅率（虧損年度不認列稅盾）"), ("da", "＋折舊攤銷"),
                   ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2026 第四季 stub FCFF（Q4 EBIT 稅後 ＋ 折舊攤銷 − Q4 資本支出）"), ("pv", "FCFF 現值（FY2026 取 stub）"), ("int", "稅後淨利息（只算有息債務利息 x 稅前負債成本 x (1 − 稅率)；未計現金利息收入，故偏保守）"),
                   ("div", "股利（＝每股股利 x 流通股數；不預測調升）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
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
            put(DC, f"{c}{rows['stub']}", f"=Q!O{QROW['oi']}-MAX(0,Q!O{QROW['oi']})*{I('tax')}+Q!O{QROW['da']}-Q!O{QROW['capex']}", None, None, "#,##0.0")
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['stub']}*{c}$7", None, None, "#,##0.0")
        else:
            put(DC, f"{c}{rows['pv']}", f"={c}{rows['fcff']}*{c}$7", None, None, "#,##0.0")
        put(DC, f"{c}{rows['int']}", f"={I('debt0')}*(Val!$B$KDROW)*(1-{I('tax')})", None, None, "#,##0.0")
        put(DC, f"{c}{rows['div']}", f"={I('dps0')}*{I('sh_out')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['gap']}", f"={c}{rows['fcff']}-{c}{rows['int']}-{c}{rows['div']}", None, None, "#,##0.0")
    row += 1
DC.column_dimensions["A"].width = 60

# =====================================================================================
# CF 頁：收支關卡
# =====================================================================================
CF = S["CF"]
put(CF, "A1", "CF — 收支關卡（個股模型原則第 10 節第 63 條）：FY2026–FY2030 五年 FCFF − 稅後利息 − 股利 合計；三情境並排，B 為基準", BOLD)
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub；FY2026 含前三季實績期間）；稅後利息＝有息債務 x 稅前負債成本 x (1 − 稅率)（未計現金利息收入）；股利＝每股 1.68 美元 x 流通股；買回屬可裁量，不計入（2026 年前三季買回 9,900、剩餘授權 12,400）。")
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
put(CF, f"A{rr}", "收支關卡 A／B／C（FY2026–FY2030 FCFF − 稅後利息 − 股利 合計，百萬美元）", BOLD)
for s, c in zip("ABC", "BCD"):
    put(CF, f"{c}{rr}", f"={c}{CFR['fcff']}-{c}{CFR['int']}-{c}{CFR['div']}", None, None, "#,##0.0")
CF.column_dimensions["A"].width = 70
# =====================================================================================
# Val 頁
# =====================================================================================
V = S["Val"]
VR = {}
put(V, "A1", "Val — 目標價（股價基準日＋12 個月；美元／股）＝DCF（情境加權）x 權重 ＋ Comparable（同業中位 P/S x 相對倍數 x TTM 營收，情境加權）x 權重", BOLD)
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），評價日 2026-09-30，推到目標時點。股權橋＝EV＋現金＋長期投資 x 計入比例 − 有息債務 − 法律應計負債（FTC 案 1,000、西班牙罰款 469）x 計入比例；推到目標時點時扣評價日後支付的股利（含已宣告的第四季 0.42，只扣一次）。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），除以基本流通股數（與同業市值同口徑；不加淨現金）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
r = 4
put(V, f"A{r}", "0.3 結論", BOLD); r += 1
for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k in ("tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "tier", "val_rating", "gate_val", "gate_chk", "rec"):
    VR[k] = r; r += 1
r += 1
put(V, f"A{r}", "0.2 折現率", BOLD); r += 1
for k, lab in (("rf", "無風險利率（美國 10 年期公債）"), ("rf_flag", "無風險利率基準日 vs 現價基準日（相差超過 2 個交易日標逾期）"), ("beta", "β"), ("erp", "股權風險溢酬"), ("ke", "股權成本 ke"), ("kd", "稅前負債成本（無風險利率＋利差）"),
               ("kdat", "稅後負債成本（有息債務）"), ("emkt", "股權市值（百萬美元，現價 x 評價日股數）"), ("dmkt", "有息債務（百萬美元）"), ("we", "股權權重"), ("wacc", "WACC"),
               ("ronic", "RONIC（＝WACC，新投資價值中性）"), ("g", "永續成長率")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.1 DCF 彙總（三情境）", BOLD); r += 1
VR["dh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("pvx", "明確期 FCFF 現值（含 stub）"), ("nop33", "FY2033 NOPAT＝MAX(0, FY2032 NOPAT x (1 + g))（持續虧損不外推到永續）"), ("tv", "永續價值＝NOPAT(FY2033) x (1 − g／RONIC)／(WACC − g)"), ("pvtv", "永續價值現值"), ("ev", "企業價值 EV"),
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋現金及約當現金（2026-09-30）"),
               ("inv", "＋長期投資 x 計入比例（In 頁 inv_k）"), ("debt", "− 有息債務（短期＋長期，帳面值）"), ("legal", "− 法律應計負債（FTC 案＋西班牙罰款）x 計入比例（In 頁 legal_k）"), ("eqv", "股權價值"), ("shv", "每股價值（美元，評價日）"), ("shvf", "加權用每股價值（美元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（美元；現金＋長期投資 − 債務 − 法律應計負債）"), ("dcf12", "DCF 情境價值推到 12 個月後（美元；加權用每股價值 x (1+ke) − 評價日後至目標時點的股利〔第四季已宣告 0.42＋FY2026 年底後、目標時點前的季度支付次數 x 0.42〕）"),
               ("tvck", "終值假設是否自洽（DCF 規格 v1.1 檢查列）：終端年（FY2032）EBIT 為正且情境企業價值排序 A≥B≥C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 股數（G6，與 PS／PSG 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（relmult_hist 同口徑讀數）"),
               ("ttm_el", "目標日在 FY2027 內已過比例（TTM＝比例 x FY2027E ＋ (1 − 比例) x FY2026E）"), ("rel", "相對倍數（歷史 PS 讀數與 PSG 讀數〔FY2027E 成長比〕幾何平均，夾在歷史區間內，Derived）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["sh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("ttm_t", "目標時點 TTM 營收（百萬美元；FY2026E 部分剔除 FTC 減項）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（百萬美元）"), ("ps_ps", "主腿每股價值（美元，目標時點）＝Comparable 主腿")):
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
for k, lab in (("own_ps", "本公司現行 P/S（現價 x 流通股〔基本，10-Q 封面〕÷ 近四季營收；與同業 P/S 及歷史相對倍數庫同為基本股數口徑；近四季營收剔除 FTC 減項 −900）"), ("own_ratio", "本公司現行倍數 ÷ 同業中位數"), ("own_rerate", "隱含重估（Comparable 目標價 ÷ 現價 − 1）"),
               ("own_pe", "本公司現行本益比（現價 ÷ 情境 B FY2027E EPS）"),
               ("rm_geo", "歷史相對倍數資料庫 geo_base（TTM 成長比；PS 與 PSG 兩讀數幾何平均；Derived）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x TTM 成長比；資料庫）"),
               ("rm_g", f"　TTM 成長比（本公司 ÷ 同業中位的 TTM 營收年增；取 {RMG['growth_ratio']['quarter']} 季，同業 {RMG['growth_ratio']['n_peers']} 家：{'、'.join(RMG['growth_ratio']['peers_used'])}）"), ("rm_cg", f"　本公司 TTM 營收年增（{RMG['growth_ratio']['quarter']}）"), ("rm_pg", "　同業中位 TTM 營收年增"), ("rm_div", "　兩讀數差異（相對；資料庫）"),
               ("rm_fg", "　前瞻成長比（敏感度用；共識 FY2027E 營收年增：本公司 ÷ 同業中位，In 頁 pfg_bkng、rm_pgf）"), ("rm_fpsg", "　前瞻 PSG 讀數（PSG 歷史中位 x 前瞻成長比；敏感度用）"), ("rm_frel", "　前瞻版相對倍數＝√(PS 讀數 x 前瞻 PSG 讀數)（只列敏感度）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "DCF 與 Comparable 落差分解（情境 B，每股，美元；G2 第 8 條）", BOLD); r += 1
for k, lab in (("gp_gap", "落差＝Comparable − DCF（目標時點；加權用 DCF）"), ("gp_sbc", "其中股票薪酬（加回版 DCF − 標準 DCF；評價日每股；P/S 主腿為股權口徑、不扣股票薪酬）"),
               ("gp_lev", "其中槓桿（P/S 主腿不加淨現金 − DCF 含淨債務；每股）"),
               ("gp_rerate", "其中相對倍數重估（相對倍數由現行本公司÷同業中位回到 rel_mult 的主腿每股差）"),
               ("gp_mult", "其中倍數與口徑（現行 P/S 乘目標時點 TTM 營收 − 加回版 DCF 企業價值，每股）"),
               ("gp_time", "其中時點（DCF 由評價日推到目標時點並扣股利的差；P/S 主腿直接在目標時點）"), ("gp_chk", "檢查：分項合計 − 落差"),
               ("gp_dcfmult", "DCF 隱含 P/S（DCF 目標時點股權價值 ÷ TTM 營收）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "情境目標價", BOLD); r += 1
for k, lab in (("t_A", "情境 A 目標價"), ("t_B", "情境 B 目標價"), ("t_C", "情境 C 目標價"), ("wsum", "情境權重合計"), ("per", "加權目標價隱含 FY2027E 本益比（分母＝情境 B 模型）"),
               ("gate_A", "收支合計 A（百萬美元，CF 頁）"), ("gate_B", "收支合計 B"), ("gate_C", "收支合計 C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（營業利益層：代理帶來的新增抽成 − 代理總預訂額上流失的抽成 − 新增總預訂額的行銷與交易成本）FY2032E：A／B／C（百萬美元）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "AI 淨效果（營收層）FY2032E：A／B／C（百萬美元）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E：情境 A − 情境 C（百萬美元）"); r += 1
VR["kl_B"] = r; put(V, f"A{r}", "AI 代理總預訂額上流失的抽成營收 FY2032E：A／B／C（百萬美元）"); r += 1
VR["kn_B"] = r; put(V, f"A{r}", "FY2032E 營業利益率：A／B／C"); r += 1
VR["ai_ref"] = r; put(V, f"A{r}", "總預訂額與抽成：FY2032E 總預訂額（B＝百萬美元，情境 B）、經 AI 代理成交的總預訂額（C）、整體抽成率（D）"); r += 1

put(V, f"B{VR['rf']}", f"={I('rf')}", None, None, "0.00%")
put(V, f"B{VR['rf_flag']}", f'=IF(ABS(NETWORKDAYS(MIN({I("rf_date")},{I("px_date")}),MAX({I("rf_date")},{I("px_date")}))-1)>2,"逾期（取值日 '+RF['date']+'）","未逾期（取值日 '+RF['date']+'）")')
put(V, f"B{VR['beta']}", f"={I('beta')}", None, None, "0.00")
put(V, f"B{VR['erp']}", f"={I('erp')}", None, None, "0.0%")
put(V, f"B{VR['ke']}", f"=B{VR['rf']}+B{VR['beta']}*B{VR['erp']}", None, None, "0.00%")
put(V, f"B{VR['kd']}", f"=B{VR['rf']}+{I('kd_sp')}", None, None, "0.00%")
put(V, f"B{VR['dmkt']}", f"={I('debt0')}", None, None, "#,##0")
put(V, f"B{VR['kdat']}", f"=B{VR['kd']}*(1-{I('tax')})", None, None, "0.00%")
put(V, f"B{VR['emkt']}", f"={I('px')}*{I('sh_val')}", None, None, "#,##0")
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
DIVW = f"({I('dps_q4')}+{I('dps0')}/4*{I('div_n')})"
Tyrs = f"(({I('tp_date')}-{I('val_date')})/365)"
put(V, f"B{VR['rel']}", f"={I('rel_adj')}", None, None, "0.00")
put(V, f"B{VR['ps_med']}", f"={I('ps_med_in')}", None, None, "0.00")
put(V, f"C{VR['ps_med']}", f"=MEDIAN(B{VR['peers'][list(PSP['peers'])[0]]}:B{VR['peer_end']})", None, None, "0.00")
put(V, f"D{VR['ps_med']}", f'=IF(ABS(C{VR["ps_med"]}-B{VR["ps_med"]})<0.005,"核對：與同業表中位一致","核對：不一致（低案覆寫或表內更動）")')
put(V, f"B{VR['ps_x']}", f"=B{VR['ps_med']}*B{VR['rel']}", None, None, "0.000")
put(V, f"B{VR['ttm_el']}", f"=({I('tp_date')}-{I('fye26')})/365", None, None, "0.000")
NONOP_KEYS = ("ncash", "inv", "debt", "legal")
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
    put(V, f"{c}{VR['ncash']}", f"={I('cash_c')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['inv']}", f"={I('lti')}*{I('inv_k')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['legal']}", f"=-({I('ftc_liab')}+{I('esp_liab')})*{I('legal_k')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-{I('debt0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{nsum}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['eqv']}/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['shvf']}", f"=({c}{VR['evf']}+{nsum})/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['nonop_ps']}", f"=({nsum})/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shvf']}*(1+$B${VR['ke']})^{Tyrs}-{DIVW}", None, None, "0.00")
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{CL[4]}{R['rev']}+(1-$B${VR['ttm_el']})*(PL!{CL[3]}{R['rev']}-PL!{CL[3]}{R['ftc']})", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{I('sh_cover')}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl_B']}", f"=PL!{CL[9]}{R['ai_cede']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kn_B']}", f"=PL!{CL[9]}{R['om']}", None, None, "0.0%")
_ebt = [f"PL!{CL[9]}{PR[s]['ebit']}" for s in "ABC"]
put(V, f"B{VR['tvck']}", f'=IF(AND({_ebt[0]}>0,{_ebt[1]}>0,{_ebt[2]}>0,B{VR["ev"]}>=C{VR["ev"]},C{VR["ev"]}>=D{VR["ev"]}),"自洽","終值假設不自洽：該情境 DCF 不作估值依據")')
put(V, f"B{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['gb']}", None, None, "#,##0")
put(V, f"C{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['ag_gb']}", None, None, "#,##0")
put(V, f"D{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['take']}", None, None, "0.00%")
put(V, f"B{VR['own_ps']}", f"={I('px')}*{I('sh_cover')}/(Q!N{QROW['rev']}-Q!N{QROW['rftc']})", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['own_pe']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['px']}/PL!{CL[4]}{PR['B']['eps']})", None, None, "0.0")
for k_, v_, f_ in (("rm_geo", RMG["geo_base"], "0.000"), ("rm_ps", RMG["ps_reading"], "0.000"), ("rm_psg", RMG["psg_reading"], "0.000"), ("rm_g", RMG["growth_ratio"]["value"], "0.000"),
                   ("rm_cg", RMG["growth_ratio"]["company_g"], "0.0%"), ("rm_pg", RMG["growth_ratio"]["peer_median_g"], "0.0%"), ("rm_div", RMG["divergence"], "0.0%")):
    put(V, f"B{VR[k_]}", v_, BLUE, None, f_)
put(V, f"B{VR['rm_fg']}", f"={I('g_own27')}/{I('rm_pgf')}", None, None, "0.000")
put(V, f"B{VR['rm_fpsg']}", f"={I('rm_psgh')}*B{VR['rm_fg']}", None, None, "0.000")
put(V, f"B{VR['rm_frel']}", f"=SQRT({I('rm_ps')}*B{VR['rm_fpsg']})", None, None, "0.000")
put(V, f"B{VR['wsum']}", f"={I('tpw_A')}+{I('tpw_B')}+{I('tpw_C')}", None, None, "0%")
put(V, f"B{VR['per']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['tp']}/PL!{CL[4]}{PR['B']['eps']})", None, None, "0.0")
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
notes = {"tpdcf": "三情境 DCF 推到目標時點（扣期間股利），依權重 25／50／25 加權", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 基本流通股數；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"BKNG {PXD} 收盤（NASDAQ，Yahoo Finance 日線，單一來源；拆股後）", "cons": "StockAnalysis（頁面價格日 2026-11-13，逾期）：36 位分析師平均；只作對照",
         "up": "", "upc": "", "tier": "五級固定規則", "val_rating": "僅依上檔空間級距", "gate_val": "同 CF 頁收支關卡 B（FY2026–FY2030 FCFF − 稅後利息 − 股利；稅後利息只算有息債務利息，未計現金利息收入）", "gate_chk": "合計小於 0＝不通過；先看收支再看估值（原則第 63 條）", "rec": "收支關卡不通過且估值評等為買進或強力買進時為收支不足（原則第 63 條）；其餘＝估值評等"}
labs = {"tpdcf": "DCF 目標價（情境加權）", "tpcomp": "Comparable 目標價（P/S 主腿，情境加權）", "tp": "目標價（DCF 與 Comparable 加權）", "px": f"現價（{PXD} 收盤）", "cons": "市場共識目標價（對照）",
        "up": "上檔空間：加權目標價", "upc": "上檔空間：Comparable 目標價", "tier": "上檔空間級距", "val_rating": "估值評等（依加權目標價上檔空間）", "gate_val": "入不敷出判定用收支合計（百萬美元，FY2026–FY2030）", "gate_chk": "入不敷出判定", "rec": "投資建議"}
for k in labs:
    put(V, f"A{VR[k]}", labs[k]); put(V, f"E{VR[k]}", notes[k])
put(V, f"B{VR['ai_tp']}", f"=B{VR['ai_B']}-D{VR['ai_B']}", None, None, "#,##0.0")
V.column_dimensions["A"].width = 70; V.column_dimensions["E"].width = 70; V.column_dimensions["D"].width = 40

# =====================================================================================
# RevDCF
# =====================================================================================
RV = S["RevDCF"]
put(RV, "A1", "RevDCF — 現價隱含什麼（情境 B 營收路徑；以封閉解反解 FY2028–FY2032 統一 EBIT 利益率，其餘輸入不變）", BOLD)
put(RV, "A2", "FCFF 對 FY2028–FY2032 EBIT 利益率為線性（EBIT 為正時），故以 m＝0 與 m＝1 兩個端點求 EV，線性內插到現價所需 EV。永續價值亦隨 FY2032 利益率線性變動。現價隱含 EV＝現價市值扣現金、加有息債務。另列 Comparable 的隱含倍數與現價的對照。", None)
RVR = {}
r = 4
for k, lab in (("px", "現價（美元）"), ("eqt", "現價隱含股權價值（百萬美元）"), ("evr", "現價隱含企業價值 EV（扣現金與長期投資 x 計入比例，加有息債務與法律應計負債）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 EBIT 利益率"), ("m0", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"), ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬美元）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-{I('cash_c')}-{I('lti')}*{I('inv_k')}+{I('debt0')}+({I('ftc_liab')}+{I('esp_liab')})*{I('legal_k')}", None, None, "#,##0")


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
put(RV, f"B{RVR['smul']}", f"=B{RVR['px']}*{I('sh_cover')}/Val!C{VR['ttm_t']}", None, None, "0.00")
put(RV, f"B{RVR['smod']}", f"=Val!B{VR['ps_x']}", None, None, "0.00")
put(RV, f"B{RVR['rv0']}", f"=PL!{CL[5]}{RBd['rev']}", None, None, "#,##0")
put(RV, f"B{RVR['w0']}", f"=Val!B{VR['wacc']}", None, None, "0.00%")
r += 1
RVR["sum"] = r
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 EBIT 利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型情境 B 平均 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 百萬美元，現價 P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC_ = S["Recon"]
put(RC_, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC_, "A2", "公司指引（Q3 2026 新聞稿，2026-11-03）：Q4 2026 間夜年增 1%–3%、總預訂額年增 2%–4%、調整後營收年增 0%–2%（匯率約 −2%）、調整後 EBITDA 約持平；FY2026 調整後 EPS 年增「低到中雙位數」。共識：StockAnalysis（頁面更新 2026-11-13）。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "指引或共識", "差距（模型 ÷ 對照 − 1）", "說明"]):
    put(RC_, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, yr, mod, cons, note, fm in (("q4rn", "Q4'26 間夜數年增", "Q4'26E", f"=Q!O{QROW['rn']}/Q!H{QROW['rn']}-1", f"={I('g_q4rn')}", "對照公司指引 1%–3%（取中點；Interested-party）", "0.0%"),
                                        ("q4gb", "Q4'26 總預訂額年增", "Q4'26E", f"=Q!O{QROW['gb']}/Q!H{QROW['gb']}-1", f"={I('g_q4gb')}", "對照公司指引 2%–4%（取中點）", "0.0%"),
                                        ("q4rev", "Q4'26 營收年增", "Q4'26E", f"=Q!O{QROW['rev']}/Q!H{QROW['rev']}-1", f"={I('g_q4rev')}", "對照公司指引：調整後營收 0%–2%（Q4 無 FTC 減項，調整後＝GAAP）", "0.0%"),
                                        ("rev26", "合併營收", "FY2026E", f"=PL!{CL[3]}{RBd['rev']}", f"={I('cons_rev26')}", "共識：StockAnalysis 平均（未註明是否含 FTC 減項 −900；模型含）", "#,##0.0"),
                                        ("rev27", "合併營收", "FY2027E", f"=PL!{CL[4]}{RBd['rev']}", f"={I('cons_rev27')}", "共識：StockAnalysis 摘要框", "#,##0.0"),
                                        ("eps27", "EPS（美元／股）", "FY2027E", f"=PL!{CL[4]}{RBd['eps']}", f"={I('cons_eps27')}", "模型為 GAAP、以評價日股數、不預測買回；共識為非 GAAP（不含無形資產攤銷、匯兌等），口徑不同", "0.00")):
    RCR[k] = r
    put(RC_, f"A{r}", lab); put(RC_, f"B{r}", yr)
    put(RC_, f"C{r}", mod, None, None, fm)
    put(RC_, f"D{r}", cons, None, None, fm); put(RC_, f"E{r}", (f"=C{r}-D{r}" if fm == "0.0%" else f"=C{r}/D{r}-1"), None, None, "0.0%")
    put(RC_, f"F{r}", note + ("（差距欄為百分點差）" if fm == "0.0%" else ""))
    r += 1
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
RCR["tpc"] = r
put(RC_, f"A{r}", "目標價對照（Interested-party，賣方預估）", BOLD); r += 1
put(RC_, f"A{r}", "共識平均目標價（StockAnalysis；頁面價格日 2026-11-13）"); put(RC_, f"D{r}", f"={I('cons_tp')}", None, None, "0.00"); put(RC_, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC_, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC_, f"F{r}", "36 位分析師；中位 213、低 150、高 267")
r += 2
RCR["armc"] = r
put(RC_, f"A{r}", "抽成率與商家占比：模型 FY2026E 對 FY2025A 實績（Derived；三年明細見本頁下方「總預訂額與抽成率的歷史」）", BOLD); r += 1
for j, h in enumerate(["項目", "年度", "模型情境 B", "實績 FY2025A", "差距（百分點）", "說明"]):
    put(RC_, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k_, lab_, fm_, nt_ in (("tm", "商家抽成率（商家營收 ÷ 商家總預訂額）", "0.00%", "FY2024A 13.57%；FY2026E 不含 FTC 減項"),
                          ("ta", "代理抽成率（代理營收 ÷ 代理總預訂額）", "0.00%", "FY2024A 13.88%"),
                          ("msh", "商家總預訂額占比", "0.00%", "FY2024A 62.9%；Booking.com 由代理轉商家")):
    RCR["armc_" + k_] = r
    put(RC_, f"A{r}", lab_); put(RC_, f"B{r}", YRS[3])
    put(RC_, f"C{r}", f"=PL!{CL[3]}{RBd[k_]}", None, None, fm_); put(RC_, f"D{r}", f"=PL!{CL[2]}{RBd[k_]}", None, None, fm_)
    put(RC_, f"E{r}", f"=C{r}-D{r}", None, None, "0.00%" if fm_ == "0.00%" else "0.000"); put(RC_, f"F{r}", nt_)
    r += 1
r += 1
RCR["rv"] = r
put(RC_, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC_, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC_, f"C{r}", SOL["label"] if SOL else "待 sens_booking.py 反解"); put(RC_, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
r += 1
RCR["solve_val"] = r
put(RC_, f"A{r}", "反解值（整本重算，割線法）"); put(RC_, f"C{r}", SOL["x"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC_, f"D{r}", SOL["base"] if SOL else None, None, None, SOL.get("fmt", "0.0000") if SOL else None); put(RC_, f"E{r}", "=IF(D{0}=\"\",\"\",C{0}/D{0}-1)".format(r), None, None, "0.0%"); put(RC_, f"F{r}", "C＝反解值、D＝基準、E＝相對基準")
r += 1
RCR["solve_chk"] = r
put(RC_, f"A{r}", "反解後加權目標價（核對：應等於現價）"); put(RC_, f"C{r}", SOL["tp"] if SOL else None, None, None, "0.00"); put(RC_, f"D{r}", f"=Val!B{VR['px']}", None, None, "0.00"); put(RC_, f"F{r}", "本列為重算靜態值，In 頁改動後須重跑敏感度與反解腳本")
r += 2
RCR["sbc"] = r
put(RC_, f"A{r}", "DCF（股票薪酬加回）讀數（G4 第 2 條；只作對照，不進加權目標價；股票薪酬占營收取近四季 Derived）", BOLD); r += 1
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C", "說明"]):
    put(RC_, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
SB = {}
for k, lab in (("pv", "股票薪酬加回的明確期現值"), ("tv", "股票薪酬加回的永續價值現值"), ("eqv", "股權價值（加回後；EV 下限依 ev_floor）"), ("shv", "每股價值（美元，評價日）"), ("d12", "推到目標時點（美元）")):
    SB[k] = r; put(RC_, f"A{r}", lab); r += 1
for s_, c_ in zip("ABC", "BCD"):
    Rr, Dd = PR[s_], DR[s_]
    put(RC_, f"{c_}{SB['pv']}", "=" + "+".join(f"{I('sbc_pct')}*PL!{CL[j]}{Rr['rev']}*DCF!{CL[j]}$5*DCF!{CL[j]}$7" for j in range(3, 10)), None, None, "#,##0.0")
    put(RC_, f"{c_}{SB['tv']}", f"={I('sbc_pct')}*PL!{CL[9]}{Rr['rev']}*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)", None, None, "#,##0.0")
    put(RC_, f"{c_}{SB['eqv']}", f"=Val!{c_}{VR['eqv']}-Val!{c_}{VR['ev']}+IF({I('ev_floor')}=1,MAX(0,Val!{c_}{VR['ev']}+{c_}{SB['pv']}+{c_}{SB['tv']}),Val!{c_}{VR['ev']}+{c_}{SB['pv']}+{c_}{SB['tv']})", None, None, "#,##0.0")
    put(RC_, f"{c_}{SB['shv']}", f"={c_}{SB['eqv']}/{I('sh_val')}", None, None, "0.00")
    put(RC_, f"{c_}{SB['d12']}", f"={c_}{SB['shv']}*(1+Val!$B${VR['ke']})^{Tyrs}-{DIVW}", None, None, "0.00")
put(RC_, f"E{SB['pv']}", "股票薪酬加回＝占營收比 x 營收，加到 FCFF（FY2026 取第四季約四分之一年）；永續價值同比例")
RCR["sbc_tp"] = r
put(RC_, f"A{r}", "DCF 目標價（股票薪酬加回，情境加權）"); put(RC_, f"B{r}", f"={I('tpw_A')}*B{SB['d12']}+{I('tpw_B')}*C{SB['d12']}+{I('tpw_C')}*D{SB['d12']}", None, None, "0.00"); put(RC_, f"E{r}", "對照：標準 DCF 目標價見 Val 頁；不進加權目標價"); r += 1
RCR["sbc_tp2"] = r
put(RC_, f"A{r}", "加權目標價（以加回後 DCF 代入，診斷對照）"); put(RC_, f"B{r}", f"={I('w_dcf')}*B{RCR['sbc_tp']}+(1-{I('w_dcf')})*Val!B{VR['tpcomp']}", None, None, "0.00"); put(RC_, f"E{r}", "只作對照"); r += 2
# ---- Val 頁 DCF↔Comparable 落差分解（G12 第 3 條；全部公式，須在 Recon 的 SB 列號定案後寫入）----
_ttm = f"C{VR['ttm_t']}"
_sh = I('sh_val')
_shb = I('sh_cover')   # P/S 主腿的每股換算用基本流通股（規格第 5 節第 1 條）
put(V, f"B{VR['gp_gap']}", f"=C{VR['ps_ps']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_sbc']}", f"=Recon!C{SB['shv']}-C{VR['shvf']}", None, None, "0.00")
put(V, f"B{VR['gp_lev']}", f"=-C{VR['nonop_ps']}", None, None, "0.00")
put(V, f"B{VR['gp_rerate']}", f"=B{VR['ps_med']}*(B{VR['rel']}-B{VR['own_ratio']})*{_ttm}/{_shb}", None, None, "0.00")
put(V, f"B{VR['gp_mult']}", f"=B{VR['own_ratio']}*B{VR['ps_med']}*{_ttm}/{_shb}-(Recon!C{SB['shv']}-C{VR['nonop_ps']})", None, None, "0.00")
put(V, f"B{VR['gp_time']}", f"=C{VR['shvf']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_chk']}", f"=B{VR['gp_sbc']}+B{VR['gp_lev']}+B{VR['gp_rerate']}+B{VR['gp_mult']}+B{VR['gp_time']}-B{VR['gp_gap']}", None, None, "0.000")
put(V, f"B{VR['gp_dcfmult']}", f"=C{VR['dcf12']}*{_sh}/{_ttm}", None, None, "0.00")
for _k in ("gp_sbc", "gp_lev", "gp_rerate", "gp_mult", "gp_time"):
    put(V, f"E{VR[_k]}", {"gp_sbc": "＝Recon 頁加回版每股價值（情境 B，評價日）− 標準 DCF 加權用每股價值（G12 第 3 條）", "gp_lev": "＝−情境 B 非營運資產每股（DCF 含淨債務、P/S 主腿不加）",
                          "gp_rerate": "＝同業中位 P/S x (rel_mult − 現行本公司÷同業中位) x 目標時點 TTM 營收 ÷ 股數；rel_mult＝In 頁相對倍數", "gp_mult": "＝現行 P/S（本公司÷同業中位 x 同業中位）x 目標時點 TTM 營收 ÷ 股數 − 加回版 DCF 企業價值每股（含下限）",
                          "gp_time": "＝加權用每股價值（評價日）− DCF 推到目標時點"}[_k])
RCR["arm"] = r
put(RC_, f"A{r}", "總預訂額與抽成率的歷史（情境 B；實績與 FY2026E 為 Derived）", BOLD)
for c_, h_ in zip("CDEFGH", ("間夜數（百萬）", "每間夜總預訂額（美元）", "總預訂額（百萬美元）", "商家占比", "商家抽成率", "代理抽成率")):
    put(RC_, f"{c_}{r}", h_, BOLD)
r += 1
for j_ in (1, 2, 3):
    c9 = CL[j_]
    put(RC_, f"A{r}", YRS[j_])
    for c_, k_, fm_ in (("C", "rn", "#,##0"), ("D", "adr", "0.00"), ("E", "gb", "#,##0"), ("F", "msh", "0.0%"), ("G", "tm", "0.00%"), ("H", "ta", "0.00%")):
        put(RC_, f"{c_}{r}", f"=PL!{c9}{RBd[k_]}", None, None, fm_)
    r += 1
r += 1
r += 1
r += 1
put(RC_, f"A{r}", "未找到：AI 代理成交的間夜與總預訂額占比、Google 與 OpenAI 的通路費率或分潤、平均每日房價金額、直接通路比例精確值、分品牌營收、FY2028 共識（見研究包）。")
RC_.column_dimensions["A"].width = 70; RC_.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。組合案另列：AI 代理不利／有利／極端不利組合案、情境 B 代理三個量逐項改用 A／C 值、需求與抽成與成本的聯動案、相對倍數的四種其他讀法與 1.00、現金扣除代收訂房款。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，百萬美元）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_DEF = []
SCN_RANGED = {r_[0] for r_ in IN_ROWS if r_[0] in NAMES_SCN and not r_[0].endswith("_B") and (r_[3] is not None or r_[5] is not None)}   # 情境 A、C 的區間各跑低／高案；情境 B 已在下方逐項列案
_FULL = {}
for r_ in IN_ROWS:   # 「情境 C：同上」在 Sens 頁寫全名
    if r_[0] != "#" and r_[0].endswith("_A"): _last = r_[1].split("：", 1)[-1]
    if r_[0] != "#" and r_[0][-2:] in ("_B", "_C") and "同上" in r_[1]: _FULL[r_[0]] = r_[1].replace("同上", _last)
for row_ in IN_ROWS:
    if row_[0] == "#": continue
    k, lab, unit, lo, base, hi = row_[:6]
    if k in NAMES_SCN and k not in SCN_RANGED or k in SENS_SKIP or k in SENS_NOMODEL: continue
    for side, v in (("低", lo), ("高", hi)):
        if v is None or (not isinstance(base, str) and base == v): continue
        if isinstance(v, str): continue
        SENS_DEF.append((k, side, {k: v}, _FULL.get(k, lab), f"基準 → {v}"))
SENS_DEF.append(("rel_adj,fwd", "高", {"rel_adj": round(_fwd, 6)}, "相對倍數的本公司成長改用共識 FY2027E 年增 10.6%（共識的 FY2026E 基期可能含 FTC 減項，偏高）", f"rel_adj＝{_fwd:.3f}"))
SENS_DEF.append(("rel_adj,exftc", "高", {"rel_adj": round(_exftc, 6)}, "相對倍數改用近四季成長比、剔除 FTC 一次性減項（本公司近四季營收加回 900；同業不變）", f"rel_adj＝{_exftc:.3f}"))
SENS_DEF.append(("rel_adj,ttm", "低", {"rel_adj": RMG["geo_base"]}, "相對倍數改用資料庫近四季成長比、含 FTC 一次性減項（v0.1 的讀法）", f"rel_adj＝{RMG['geo_base']:.3f}"))
SENS_DEF.append(("rel_adj,ps_only", "低", {"rel_adj": RMG["sens"]["ps_only"]}, "相對倍數只用 PS 讀數（歷史相對中位）", f"rel_adj＝{RMG['sens']['ps_only']:.3f}"))
SENS_DEF.append(("rel_adj,psg_only", "低", {"rel_adj": RMG["sens"]["psg_only"]}, "相對倍數只用 PSG 讀數（資料庫近四季成長比，含 FTC 減項）", f"rel_adj＝{RMG['sens']['psg_only']:.3f}"))
SENS_DEF.append(("rel_adj,one", "低", {"rel_adj": 1.0}, "相對倍數＝1.00（G16 第 3 節第 5 條診斷案）", "rel_adj＝1.000"))
SENS_DEF.append(("cash_c,trav", "低", {"cash_c": sg("cash")[1] - 6450}, "現金扣除代收的旅客訂房款（遞延商家預訂 6,450；應收款 4,317 未加回，偏嚴）", f"cash_c＝{sg('cash')[1] - 6450:,.0f}"))
SENS_DEF.append(("ag_bear", "低", {"agp_B": 0.25, "agc_B": 0.45}, "AI 代理不利組合：情境 B 的代理占比與抽成流失改用情境 C 值（agp_B＝0.25、agc_B＝0.45）", "agp_B、agc_B＝C 值"))
SENS_DEF.append(("ag_bull", "高", {"agu_B": 0.30, "agc_B": 0.10}, "AI 代理有利組合：情境 B 的新增需求比例與抽成流失改用情境 A 值（agu_B＝0.30、agc_B＝0.10）", "agu_B、agc_B＝A 值"))
SENS_DEF.append(("ag_worst", "低", {"agp_B": 0.40, "agu_B": 0.0, "agc_B": 0.60}, "AI 代理極端不利組合：FY2032 代理占四成總預訂額、無新增需求、抽成流失六成（壓力測試，超出情境 C）", "agp_B＝0.40、agu_B＝0、agc_B＝0.60"))
for k_, v_, side_, lab_ in (("agp_B", 0.10, "低", "情境 B 代理占比改用 A 值 10%"), ("agp_B", 0.25, "高", "情境 B 代理占比改用 C 值 25%"),
                            ("agu_B", 0.05, "低", "情境 B 新增需求比例改用 C 值 5%"), ("agu_B", 0.30, "高", "情境 B 新增需求比例改用 A 值 30%"),
                            ("agc_B", 0.10, "低", "情境 B 抽成流失比例改用 A 值 10%"), ("agc_B", 0.45, "高", "情境 B 抽成流失比例改用 C 值 45%")):
    SENS_DEF.append((k_, side_, {k_: v_}, lab_, f"{k_}＝{v_}"))
SENS_DEF.append(("g_rn27,g_ad27", "低", {"g_rn27": 0.02, "g_ad27": 0.0}, "旅遊需求同時轉弱：FY2027 間夜年增 2%、每間夜總預訂額持平", "g_rn27＝0.02、g_ad27＝0"))
SENS_DEF.append(("g_rn27,g_ad27", "高", {"g_rn27": 0.08, "g_ad27": 0.04}, "旅遊需求同時轉強：FY2027 間夜年增 8%、每間夜總預訂額 +4%", "g_rn27＝0.08、g_ad27＝0.04"))
SENS_DEF.append(("tm32,ta32", "低", {"tm32": 0.130, "ta32": 0.130}, "抽成率同時下滑：FY2032 商家與代理抽成率皆 13.0%", "tm32、ta32＝0.130"))
SENS_DEF.append(("mk32,fx32", "低", {"mk32": 0.052, "fx32": 0.185}, "成本同時不利：FY2032 行銷占總預訂額 5.2%、固定費用占營收 18.5%", "mk32＝0.052、fx32＝0.185"))
SENS_DEF.append(("mk32,fx32", "高", {"mk32": 0.040, "fx32": 0.145}, "成本同時有利：FY2032 行銷占總預訂額 4.0%、固定費用占營收 14.5%", "mk32＝0.040、fx32＝0.145"))
SENS_DEF.append(("tm32,ta32", "高", {"tm32": 0.140, "ta32": 0.145}, "抽成率同時上升：FY2032 商家 14.0%、代理 14.5%（付款與廣告變現提高）", "tm32＝0.140、ta32＝0.145"))
SENS_DEF.append(("g_rn32,g_ad32", "低", {"g_rn32": 0.02, "g_ad32": 0.0}, "長期需求轉弱：FY2032 間夜年增 2%、每間夜總預訂額持平", "g_rn32＝0.02、g_ad32＝0"))
SENS_DEF.append(("g_rn32,g_ad32", "高", {"g_rn32": 0.06, "g_ad32": 0.035}, "長期需求轉強：FY2032 間夜年增 6%、每間夜總預訂額 +3.5%", "g_rn32＝0.06、g_ad32＝0.035"))
SENS_DEF.append(("ag_worst,tm32,ta32", "低", {"agp_B": 0.40, "agu_B": 0.0, "agc_B": 0.60, "tm32": 0.130, "ta32": 0.130}, "被代理侵蝕的完整空方情境：AI 極端不利組合＋抽成率同時降到 13.0%", "ag_worst＋tm32、ta32＝0.130"))
SENS_DEF.append(("ag_bull,g_rn27,tm32", "高", {"agu_B": 0.30, "agc_B": 0.10, "g_rn27": 0.08, "tm32": 0.140}, "代理後端的完整多方情境：AI 有利組合＋FY2027 間夜 8%＋商家抽成率 14.0%", "ag_bull＋g_rn27＝0.08＋tm32＝0.140"))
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
    put(SE, f"G{r}", "重算值（sens_booking.py）" if cs else "未重算")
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
_fpk = [(i_, k) for i_, (k, row_) in enumerate(num_inputs) if isinstance(row_[4], (int, float)) and not isinstance(row_[4], bool) and k not in OVR and k not in ("px", "rf")]
terms = [f"{(i_ % 7) + 1}*In!E{INR[k]}" for i_, k in _fpk]
put(SE, f"D{r}", "=" + "+".join(terms), None, None, "0.000000")
r += 1
SE_FP0 = r
put(SE, f"A{r}", "In 頁輸入指紋（Sens 重跑時）"); put(SE, f"D{r}", (SENS or {}).get("fp"), None, None, "0.000000")
r += 1
SE_STATUS = r
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_booking.py；現價與 rf 不入指紋，每週換價不觸發 STALE）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
_nd = dict(num_inputs)
fp_val = sum(((i_ % 7) + 1) * _nd[k][4] for i_, k in _fpk)
BUILD_ID = "booking-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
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


DIR_UNDET = False
DIR_TXT = ""
if _so and SENS:
    _px = sg("px")[1]
    _tb, _tp_ = SENS["base_tp"], _so["tp"]
    _ub, _up_ = _tb / _px - 1, _tp_ / _px - 1
    DIR_UNDET = _tier(_ub) != _tier(_up_)
    DIR_TXT = (f"基準（PS 與前瞻 PSG 幾何平均）加權目標價 {_tb:.2f} 美元、上檔空間 {_ub:+.1%}、評等 {_tier(_ub)}；只用 PS 讀數（相對倍數 {RMG['sens']['ps_only']:.3f}）加權目標價 {_tp_:.2f} 美元、上檔空間 {_up_:+.1%}、評等 {_tier(_up_)}。")
DIR_BANNER = ("方向未定（兩讀數評等落在不同級距）：" + DIR_TXT + " 判準於看結果前寫定：兩讀數評等不同級距即標方向未定並列兩讀數，不另換方法；主表仍依規格取基準。") if DIR_UNDET else ""
PB_ = PR["B"]
put(RD, "A1", FX("Booking Holdings（BKNG）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), "（本版未預設投資觀點；Tokenomics：不適用）"))
put(RD, "A2", ("方向未定（兩讀數評等不同級距，並列見 A51）。" if DIR_UNDET else "") + f"v0.2 要點（{BUILDDATE.isoformat()}）：(1) 相對倍數的成長比改為兩邊同為 FY2027E，本公司取模型情境 B 並剔除 FTC 一次性減項 −900（v0.1 用近四季年增 8.1%，把一次性減項當成成長放慢，相對倍數只有 {RMG['geo_base']:.3f}）；(2) 相對倍數夾在近 20 季相對 P/S 的最低與最高之間；(3) Comparable 每股改除以基本流通股；(4) 目標時點近四季營收剔除 FTC 減項。DCF 不變。樣板＝Shopify v0.1（版面、檢查與流程，平台抽成結構）；美股口徑參照 HubSpot；依 G16 規則與 DCF 標準規格 v1.1.4。會計年度＝曆年：FY2026E＝前三季實績（Q1'26–Q3'26）＋第四季預測；股數與每股數字為 2026-04-02 一拆二十五後。"
              f"市場輸入建置時讀資料檔：BKNG {PXD} 收盤（Yahoo Finance）、美國 10 年期公債 {RF['value']:.2%}（{RF['date']}，{RF['tag']}）、同業中位 P/S 取 {PXD} 現價口徑（{len(PSP['peers'])} 家）、歷史相對倍數方法 v2（geo_base {RMG['geo_base']:.3f}＝PS 讀數 {RMG['ps_reading']:.3f} 與近四季成長比 PSG 讀數 {RMG['psg_reading']:.3f} 幾何平均；本模型改用 FY2027E 成長比，見 A41）。"
              "營收推導：間夜數 x 每間夜總預訂額＝總預訂額；商家與代理總預訂額各乘抽成率得商家營收、代理營收；廣告及其他另列。AI 代理以「占總預訂額比例、其中新增需求比例、抽成流失比例」三個量作用在總預訂額與抽成上。DCF（標準 FCFF）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%。")
put(RD, "A3", FX("命題（營運因果）：(1) 對上投資主軸——軟體地圖「電商、旅遊與本地服務平台」次產業，AI 方向「分歧」。被代理侵蝕的一面：AI 代理（ChatGPT、Gemini、Google AI Mode）可能直接替使用者比價訂房，繞過 Booking 的搜尋入口（付費搜尋與 SEO 是最大的獲客通路），並把比價權與通路費拿走、壓低抽成；"
              "Google AI Mode 2026-08 起在美國提供對話內訂房，夥伴同時有 Booking.com、Priceline 與 Marriott、Hilton 等直訂連鎖（Interested-party，媒體報導）。成為代理後端的一面：代理要完成訂房仍需要庫存、價格、評論、會員與支付，Booking.com 與 Priceline 在 Google AI Mode 內仍是交易方，公司也與 OpenAI 做付費轉介。"
              "可驗證的現況：AI 轉介的間夜「遠低於」Booking.com 的 1%（公司說法）；行銷費用占總預訂額 Q3'26 4.8%（上年 4.7%），10-Q 寫明 SEO 下降、聯盟行銷成長較快（Verified）；直接通路約五成五、由「年增」轉為「與上年相近」（公司說法）。"
              "核心問題：間夜成長（Q3'26 年增約 7%）與抽成率（營收 ÷ 總預訂額約 13.7%）能否維持，以及直接流量占比能否守住。",
              e('" (2) 市場定價：現價 "&TEXT(' + Vv("px") + ',"0.00")&" 美元＝情境 B FY2027E 本益比 "&TEXT(' + Vv("own_pe") + ',"0.0")&" 倍，現價隱含 FY2028–FY2032 EBIT 利益率 "&TEXT(RevDCF!B' + str(RVR["m1"]) + ',"0.0%")&"，與模型情境 B 的 "&TEXT(RevDCF!B' + str(RVR["m0"]) + ',"0.0%")&" 相近；情境 B 已含 AI 代理使 FY2032E 營業利益淨減 "&TEXT(-' + Vv("ai_B", "C") + ',"#,##0")&" 百萬美元、整體抽成率降到 "&TEXT(' + Vv("ai_ref", "D") + ',"0.00%")&"。換言之，現價與「溫和侵蝕」的營運路徑大致相符；賣方共識目標價 "&TEXT(' + Vv("cons") + ',"0.00")&" 美元（Interested-party）比現價高 "&TEXT(' + Vv("cons") + '/' + Vv("px") + '-1,"0%")&"，賣方的 AI 假設未揭露（未找到）。模型與市場的主要差距在倍數：本公司現行 P/S 為同業中位的 "&TEXT(' + Vv("own_ratio") + ',"0.00")&" 倍，歷史相對倍數 "&TEXT(' + Vv("rel") + ',"0.00")&" 倍。"'),
              e('" (3) 上檔空間：加權目標價 "&TEXT(' + Vv("tp") + ',"0.00")&" 美元、上檔 "&TEXT(' + Vv("up") + ',"+0.0%;-0.0%")&"，投資建議 "&' + Vv("rec") + '&"。AI 代理三個量、間夜與每間夜總預訂額路徑、抽成率與費用率路徑皆為 [Assumed]。"')))
put(RD, "A4", FX("核心問題的數字：FY2032E AI 淨效果（營業利益層：代理帶來的新增抽成 − 代理總預訂額上流失的抽成 − 新增總預訂額的行銷與交易成本）三情境 ", T0(Vv("ai_B"), "#,##0"), "／", T0(Vv("ai_B", "C"), "#,##0"), "／", T0(Vv("ai_B", "D"), "#,##0"),
                 " 百萬美元；營收層 ", T0(Vv("ai_net"), "#,##0"), "／", T0(Vv("ai_net", "C"), "#,##0"), "／", T0(Vv("ai_net", "D"), "#,##0"), "，其中流失的抽成 ",
                 T0(Vv("kl_B"), "#,##0"), "／", T0(Vv("kl_B", "C"), "#,##0"), "／", T0(Vv("kl_B", "D"), "#,##0"), "；FY2032E 營業利益率 ", T0(Vv("kn_B"), "0.0%"), "／", T0(Vv("kn_B", "C"), "0.0%"), "／", T0(Vv("kn_B", "D"), "0.0%"),
                 "；情境 B FY2032E 總預訂額 ", T0(Vv("ai_ref"), "#,##0"), " 百萬美元、經 AI 代理成交 ", T0(Vv("ai_ref", "C"), "#,##0"), " 百萬美元，整體抽成率 ", T0(Vv("ai_ref", "D"), "0.00%"), "。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 美元（BKNG，",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤）；" + ("方向未定：只用 PS 讀數時評等不同（見 A51）；" if DIR_UNDET else "") + "收支合計（FY2026–FY2030，情境 B）", T0(Vv("gate_B"), "#,##0"), " 百萬美元（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（美元）；市場共識目標價 ", T0(Vv("cons"), "0.00"), " 美元（Interested-party，對照）。"))
put(RD, "A7", FX("觀察二：現價隱含企業價值 ", T0(f"RevDCF!B{RVR['evr']}", "#,##0"), " 百萬美元，隱含 FY2028–FY2032 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，模型情境 B 為 ",
                 T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "；WACC ", T0(Vv("wacc"), "0.00%"), "（美國無風險利率 ", T0(I("rf"), "0.00%"), "、β ", T0(I("beta"), "0.00"), "、有息債務 ", T0(I("debt0"), "#,##0"), " 百萬美元），永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"), "。"))
put(RD, "A8", FX("觀察三（總預訂額與抽成）：情境 B 間夜 FY2025A ", T0(f"PL!{CL[2]}{PB_['rn']}", "#,##0"), " → FY2026E ", T0(f"PL!{CL[3]}{PB_['rn']}", "#,##0"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['rn']}", "#,##0"),
                 " 百萬；總預訂額 FY2025A ", T0(f"PL!{CL[2]}{PB_['gb']}", "#,##0"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['gb']}", "#,##0"), " 百萬美元；整體抽成率 FY2025A ", T0(f"PL!{CL[2]}{PB_['take']}", "0.00%"), " → FY2026E ", T0(f"PL!{CL[3]}{PB_['take']}", "0.00%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['take']}", "0.00%"),
                 "；商家占比 FY2026E ", T0(f"PL!{CL[3]}{PB_['msh']}", "0.0%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['msh']}", "0.0%"), "；營業利益率 FY2026E ", T0(f"PL!{CL[3]}{PB_['om']}", "0.0%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['om']}", "0.0%"), "。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 美元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋非營運資產 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"),
                 "；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍；Comparable 假設回到 ", T0(Vv("rel"), "0.00"), " 倍（歷史相對倍數）。"))
put(RD, "A10", FX("觀察五（成長）：情境 B 營收年增 FY2026E ", T0(f"PL!{CL[3]}{IX['yoy']}", "0.0%"), "（含 FTC 減項）、FY2027E ", T0(f"PL!{CL[4]}{IX['yoy']}", "0.0%"), "、FY2032E ", T0(f"PL!{CL[9]}{IX['yoy']}", "0.0%"),
                  "；FY2027E 營收 ", T0(f"Recon!C{RCR['rev27']}", "#,##0"), " 百萬美元，對共識 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "；Q4'26E 間夜年增對公司指引差 ", T0(f"Recon!E{RCR['q4rn']}", "+0.0%;-0.0%"), "、總預訂額年增差 ", T0(f"Recon!E{RCR['q4gb']}", "+0.0%;-0.0%"), "、營收年增差 ", T0(f"Recon!E{RCR['q4rev']}", "+0.0%;-0.0%"), "（百分點）。"))
put(RD, "A11", FX(("方向未定。" if DIR_UNDET else ""), "橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）；DCF ", T0(Vv("tpdcf"), "0.00"), "、Comparable ", T0(Vv("tpcomp"), "0.00"),
                  " 美元。間夜與每間夜總預訂額路徑、商家占比與抽成率、AI 代理三個量、行銷與固定費用率、永續成長率為 Assumed。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，美元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "＋非營運資產項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含淨債務與法律應計負債每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "；P/S 主腿不加）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "）。"))
put(RD, "A13", "情境分化依據：A／B／C 只在 AI 代理三個量分化——FY2032 AI 代理帶來的總預訂額占比（10%／15%／25%，由 FY2026E 0.5% 線性）、其中屬新增需求的比例（30%／15%／5%，其餘由直接通路或付費搜尋移轉）、代理總預訂額上的抽成流失比例（10%／25%／45%）。"
              "間夜、每間夜總預訂額、商家占比、抽成率與費用率三情境相同；行銷費用率三情境相同（代理通路的分潤視為抽成流失，不另算行銷節省）。依據：AI 轉介遠低於 1% 間夜、AI 助理轉換率約兩倍（公司說法）；Google AI Mode 對話內訂房夥伴含 OTA 與直訂連鎖、收費未揭露（媒體報導）。分化幅度為判斷，不是觀測值；權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格與樣板的偏離：(1) 公司不揭露平均房價金額，以「每間夜總預訂額」（總預訂額 ÷ 間夜，含機票與租車）代替 ADR；抽成率以營收 ÷ 總預訂額（Derived）表示，AI 代理效果為 Assumed；(2) Booking 無營收成本科目，標準損益表的營業成本列銷售及其他費用（交易成本）；"
              "(3) EBIT（DCF）＝GAAP 營業利益（股份薪酬計為費用）；FY2026E 含 FTC 案一次性減項（營收 −900、一般及行政 −100），預測年不再發生，費用率起點剔除；(4) 股權橋扣有息債務（帳面值，多為歐元債）與法律應計負債（FTC 1,000、西班牙罰款 469，legal_k），加長期投資（inv_k）；"
              "(5) 第四季已宣告股利 0.42 只在 DCF 推到目標時點時扣一次，股權橋不扣；(6) 收支關卡期間 FY2026–FY2030，股利每年 1.68 美元 x 流通股、不預測調升與買回；(7) 預測年不預測歐元債匯兌與股權投資損益。")
put(RD, "A15", "路線歸屬：Booking 屬 AI 軟體地圖「電商、旅遊與本地服務平台」次產業（AI 方向分歧：被代理侵蝕的代表命題）；模型檔放 software_ai/booking。整合由主持者依 README.md「整合待辦」處理。")
put(RD, "A16", "已知限制：AI 代理成交的間夜與總預訂額占比、Google 與 OpenAI 的通路費率、平均房價金額、直接通路比例精確值、分品牌營收、FY2028 共識均未找到（見 research_booking.md）；同業只有 3 家（Expedia、Airbnb、Trip.com），中位數就是中間那家 Trip.com 的倍數，兩端的 Airbnb 與 Expedia 差距很大（Sens 列 ps_med_in 低案與 rel_adj 區間）。因此同業中位數實際由 Trip.com 一家決定，同業比較高度依賴這一家的倍數。補同業（MakeMyTrip、TripAdvisor、trivago、Despegar）留給後續版本，需先把收盤價進收盤檔。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家。逾期值仍列入，下次改版更新。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("Seg→Q→PL", "Q3'26 間夜、總預訂額與營收 x 上年同期季節性 x (1＋h_q4)", "Q4'26E 與 FY2026E 間夜、總預訂額、營收", "最新季水準與季節性，依公司指引下修"),
       ("In→PL", "間夜年增（g_rn27、g_rn32）、每間夜總預訂額年增（g_ad27、g_ad32）、AI 代理占比（ag26、agp）與新增需求比例（agu）", "總預訂額", "間夜↑、房價↑或代理新增需求↑→總預訂額↑"),
       ("In→PL", "商家占比（ms32）、抽成率（tm32、ta32）、AI 代理抽成流失（agc）", "商家營收、代理營收", "抽成率↑→營收↑；流失↑→營收↓"),
       ("In→PL", "廣告及其他年增（g_adv27、g_adv32）", "廣告及其他營收", "KAYAK、OpenTable 與 Booking.com 廣告"),
       ("In→PL", "行銷與銷售及其他費用占總預訂額（mk32、so32）", "變動費用", "SEO 下降、付費通路上升→行銷費用率↑"),
       ("In→PL", "固定費用占營收（fx32）、折舊、股份薪酬", "營業利益", "營運槓桿；轉型計畫"),
       ("PL→DCF", "EBIT、折舊、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數、債務與法律應計負債", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（BKNG，{FN.PXFILE}，Yahoo Finance，單一來源）；美國 10 年期公債 {RF['value']:.2%}（{RF['date']}，{'美國財政部數據，Advisor Perspectives 轉載' if FN.RF_LOCAL else 'software_ai/data/market_params_' + FN.PX.DATE + '.json，CBOE ^TNX'}）；同業 P/S {PXD}（peer_ps.d/{FN.PX.DATE}/booking.csv）；β StockAnalysis 5 年 {sg('beta_ss')[1]}（快照 {sg('beta_ss')[3]}）、Yahoo Finance 5 年 {sg('beta_yh')[1]}（快照 {sg('beta_yh')[3]}）。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 美元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF({Vv("ev","C")}<0,"是","否")'), "；現價隱含企業價值為負：", e(f'IF(RevDCF!B{RVR["evr"]}<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'), "）；終值自洽檢查：", e(Vv("tvck")), "；永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"),
                  e(f'IF({Vv("tvsh","C")}>0.8,"（超過 80%，標示）","")'), "。FY2026 營收對共識 ", T0(f"Recon!E{RCR['rev26']}", "+0.0%;-0.0%"), "（10% 界線：",
                  e(f'IF(ABS(Recon!E{RCR["rev26"]})>0.1,"觸發","未觸發")'), "）。WACC ", T0(Vv("wacc"), "0.00%"), "（β ", T0(I("beta"), "0.00"), "）。"))
put(RD, "A31", "重判觸發點：(1) Q4'26（2027-02 公布）間夜年增低於 1% 或 2027 年第一季指引間夜低於 3%；(2) 行銷費用占總預訂額連兩季年增超過 0.2 個百分點，或直接通路比例由「五成五左右」下降；(3) 營收 ÷ 總預訂額（剔除一次性）下降超過 0.3 個百分點；"
              "(4) 公司揭露 AI 代理轉介超過 5% 間夜，或 Google、OpenAI 對 OTA 收取通路費的條件；(5) FTC 和解金額超過已認列的 1,000 百萬美元；(6) 美國 10 年期公債或 β 大幅變動（見 Sens）。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("AI 代理繞過 Booking 的搜尋入口、壓低抽成", "是（agc 三情境，10%／25%／45%；ag_worst 壓力案）", "代理可能掌握比價與結帳、收通路費或導向飯店直訂；Google、OpenAI 條件未揭露", "營收 ÷ 總預訂額、直接通路比例"),
         ("AI 代理只是通路移轉、無新增需求", "是（agu 三情境）", "AI 轉介遠低於 1% 間夜；新增或移轉無法觀測", "間夜年增、AI 轉介占比揭露"),
         ("付費搜尋與 SEO 成本上升", "部分（mk32 Sens 低高值；三情境相同）", "Q3'26 行銷費用率 4.8%（上年 4.7%），SEO 下降", "行銷費用占總預訂額"),
         ("旅遊需求與地緣政治（中東衝突、機票上漲）", "是（h_q4、g_rn27 Sens 與需求聯動案）", "Q4'26 指引間夜只增 1%–3%", "季度間夜年增"),
         ("監管與訴訟（FTC、歐盟 DMA、西班牙 CNMC、各國調查）", "部分（已認列負債 1,469 扣入股權橋；新案不建模）", "FTC 可能求償超過已認列金額；DMA 限制比價條款", "附註 13 或有負債"),
         ("歐元債匯兌與股權投資損益", "否（預測年不預測）", "實績年營業外波動大（FY2025 −1,297）", "營業外淨額")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Seg／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{VDATE}_Booking個股模型_v{VER}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，PS 與 PSG，方法 v2）：資料庫 geo_base ", T0(Vv("rm_geo"), "0.000"), "（PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "、PSG 讀數 ", T0(Vv("rm_psg"), "0.000"),
                  "，兩讀數差 ", T0(Vv("rm_div"), "0%"), e(f'IF({Vv("rm_div")}>0.3,"，大於 30%","，未超過 30%")'),
                  f"）是近四季成長比的讀法，v0.2 起只作對照：本公司近四季年增 {_GR['company_g']:.1%} 含 FTC 一次性減項 −900，剔除後是 {_g_ex:.1%}（同業中位 {_GR['peer_median_g']:.1%}，{_GR['quarter']} 季 {_GR['n_peers']} 家）。基準改為兩邊同為 FY2027E：本公司取模型情境 B、剔除 FTC，年增 ", T0(I("g_own27"), "0.0%"), "；同業中位 ", T0(I("rm_pgf"), "0.0%"), "；成長比 ", T0(Vv("rm_fg"), "0.000"),
                  "，前瞻 PSG 讀數 ", T0(Vv("rm_fpsg"), "0.000"), "，相對倍數＝√（PS 讀數 x 前瞻 PSG 讀數）＝", T0(I("rel_raw"), "0.000"), "，夾在近 20 季相對 P/S 的 ", T0(I("rm_pslo"), "0.000"), "～", T0(I("rm_pshi"), "0.000"), " 之內後為 ", T0(I("rel_adj"), "0.000"), "。同業名單在看結果前定好：線上旅行社（Expedia、Trip.com）與另類住宿平台（Airbnb）；MakeMyTrip、TripAdvisor、trivago、Despegar 不在本批收盤檔（缺）。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 美元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 美元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 美元；股份薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived；低於 15%，G13 延伸期收斂不適用），主模型已計為費用，加回讀數只作對照。"))
put(RD, "A43", FX("股數（DCF 規格第 3a 節）：基準＝2026-09-30 流通股 ", T0(I("sh_out"), "#,##0.0"), " 百萬＋RSU ", T0(I("rsu_n"), "0.00"), "＋PSU ", T0(I("psu_n"), "0.00"), "＋選擇權 ", T0(I("opt_n"), "0.000"), " 百萬（履約價 ", T0(I("opt_k"), "0.00"), " 美元）以庫藏股法＝",
                  T0(I("sh_val"), "#,##0.0"), " 百萬股（Derived；一拆二十五後）；Sens 低案＝流通股、高案＝全部 RSU、PSU 與選擇權。現金、債務與股數同為 2026-09-30；第四季的買回不預測。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑）乘相對倍數乘目標日 TTM 營收，除以基本流通股數（不扣淨債務、Booking 無非控制權益）。股數口徑：所有 P/S 倍數（本公司現行、同業、歷史相對倍數庫）一律用基本流通股（市值＝價格 x 流通股），Comparable 每股價值同樣除以基本流通股（v0.2 起；把現價的倍數代回去才會得到現價），DCF 每股價值除以稀釋股數；WACC 權重與反向 DCF 的現價股權價值亦用稀釋股數。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。Trip.com 報表為人民幣、P/S 以資料商美元市值 ÷ 美元換算營收；Expedia、Airbnb 報表為美元。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：現金流為美元，" + ("取現價同日美國財政部 10 年期（Advisor Perspectives 轉載；共用檔 market_params_" + FN.PX.DATE + ".json 的 US 值取值日 2026-12-02 已逾期，本模型不用）＝" if FN.RF_LOCAL else "讀 software_ai/data/market_params_" + FN.PX.DATE + ".json 的 US＝") + f"{RF['value']:.2%}（{RF['date']}，{RF['tag']}）；ERP 5%，β＝StockAnalysis 5 年 {sg('beta_ss')[1]} 與 Yahoo Finance 5 年 {sg('beta_yh')[1]} 各自 Blume 調整後平均（區間 ∓0.30）；稅前負債成本＝rf＋0.5%。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：Booking 的 AI 需求端證據（公司說法與媒體報導，Interested-party）：LLM 轉介遠低於 1% 間夜、ChatGPT 新模型後自然轉介增加、與 OpenAI 的付費轉介成長；Priceline、Agoda AI 助理使用者轉換率約兩倍；Google AI Mode 對話內訂房（2026-08，美國）。Booking 不自建 AI 算力。")
put(RD, "A48", "未找到／未查（缺哪個數字）：AI 代理成交間夜與總預訂額占比；Google、OpenAI 對 OTA 的通路費率；平均房價金額；直接通路比例精確值；分品牌營收；FY2028 共識；第二個股價來源。")
put(RD, "A49", "量測到的事實（Verified，逐列見 Q、Seg、Hist 頁與 facts_booking.csv）：季度與年度 US GAAP 科目、營收三類、間夜、商家與代理總預訂額、資產負債表、法律應計負債、股數、RSU、PSU、選擇權、已宣告股利；Interested-party：公司指引、直接通路比例與 AI 轉介說法、共識與媒體報導；"
              "Derived：每間夜總預訂額、商家占比、抽成率、費用率、β（Blume）、相對倍數；Assumed（區間見 In 頁）：間夜與每間夜總預訂額年增、商家占比、抽成率、廣告年增、AI 代理三個量、費用率、稅率、營運資金、ERP、永續成長率、情境權重。")
put(RD, "A50", "DCF 標準規格 v1.1.4 套用：(1) NOPAT＝EBIT − MAX(0, EBIT) x 稅率；(2) Val 頁『終值假設是否自洽』檢查列；(3) 第 3a 節：現金全額計入、長期投資依 inv_k、有息債務以帳面值扣除、法律應計負債依 legal_k 扣除，RSU、PSU 全數、選擇權庫藏股法；Booking 無非控制權益；評價日後宣告的股利只在推到目標時點時扣一次。")
if DIR_UNDET:
    put(RD, "A51", DIR_BANNER)
_SC = list((SENS or {}).get("cases", {}).items())
_NG = [(k, v) for k, v in _SC if isinstance(v.get("gate"), (int, float)) and v["gate"] < 0]
put(RD, "A52", FX("失效條件（可觀察）：收支關卡（FY2026–FY2030 FCFF − 稅後利息 − 股利，情境 B ", T0(Vv("gate_B"), "#,##0"), " 百萬美元）", e(Vv("gate_chk")), "；敏感度 ", str(len(_SC)), " 案中收支關卡不通過 ", str(len(_NG)), " 案。",
                  "估值評等（", e(Vv("val_rating")), "）的推翻條件見重判觸發點與 Recon 頁反解。"))
put(RD, "A53", "待判斷（交專案負責人）：(0) 現金含代收的旅客訂房款（遞延商家預訂 6,450），本版全額計入現金，Sens 列扣除案（應收款 4,317 未加回，扣全額偏嚴）；(1) 法律應計負債（FTC 1,000、西班牙罰款 469）是否全額扣入股權橋（本版扣，Sens 列 legal_k）；(2) 同業名單是否加入 MakeMyTrip、TripAdvisor、trivago、Despegar（需先補收盤檔；現行 3 家的中位數由 Trip.com 一家決定）；(3) 營運資金流入（商家模式的旅客預付款）本版不計，wc_k＝0（Sens 低案 −15%）。")
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_booking.py → data/facts_booking.csv、data/research_booking.md"),
                              ("官方資料", "Booking 季度新聞稿（SEC EDGAR 8-K 附件 99.1，Q4'24–Q3'26）、10-Q（Q1–Q3 2026、Q3 2025）、10-K（FY2025、FY2024）、SEC XBRL companyfacts；URL 見 facts_booking.csv 出處欄"),
                              ("現價", f"{FN.PXFILE}（BKNG 與同業 EXPE、ABNB、TCOM）"),
                              ("利率與 β", "美國財政部 10 年期（Advisor Perspectives 轉載）、StockAnalysis 統計頁、Yahoo Finance"), ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw/BKNG.txt、EXPE.txt、ABNB.txt、peer_ps.d/{FN.PX.DATE}/booking.csv、out/booking.json）"),
                              ("AI 代理與市場", "Booking Q3'26 新聞稿與法說（PhocusWire 整理）、Skift（Google AI Mode 訂房）；StockAnalysis 預估頁")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW, "SGR": SGR,
          "SEGCHK": SEGCHK, "SEG_EB_CHK": SEG_EB_CHK, "HCHK1": HCHK1, "HCHK2": HCHK2, "HCHK3": HCHK3, "HCHK4": HCHK4, "HR_": HR_,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
