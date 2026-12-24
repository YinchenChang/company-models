#!/usr/bin/env python3
"""Netflix（NASDAQ NFLX）個股模型 v0.2：命題（會員與 ARM 成長能否延續、廣告層能否放大、AI 降低內容成本有多少留在公司手上）
＋營收分部（四地區 × 付費會員 × 訂閱 ARM，加廣告）＋內容攤銷與內容現金支出分開（FCFF 以現金支出計）→ 損益 → DCF／P/S 主腿 → 目標價（美元，每股）。

用法：
  python3 software_ai/netflix/build_netflix.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_netflix.py 逐案整本重算用）
本版未預設投資觀點。金額＝百萬美元（US GAAP），會計年度＝曆年；股數已按 2025-11-14 一拆十調整。
歷史數字取自 facts_netflix.py（同一份資料寫出 data/facts_netflix.csv）。樣板：software_ai/alibaba/（版面、檢查與流程）；訂閱營收拆法參照 software_ai/adobe/；
內容與 IP（攤銷）參照 software_ai/nintendo/。Tokenomics：不適用（Netflix 不自建算力；媒體生成無 Tokenomics 名稱）。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_netflix as FN  # noqa: E402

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
REGS = ["ucan", "emea", "latam", "apac"]
RNAME = {"ucan": "UCAN", "emea": "EMEA", "latam": "LATAM", "apac": "APAC"}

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


# ---- 事實序列與衍生常數（Python 端只用來設敏感度低／高值與說明，不進主模型公式）----
QD = FN.QDATA
def qsum(k, a, b): return sum(v for v in QD[k][a:b] if v is not None)
SBC_PCT = qsum("sbc", 4, 8) / qsum("rev", 4, 8)
OCOR9 = (qsum("cor", 5, 8) - qsum("amort", 5, 8)) / qsum("rev", 5, 8)
DA9 = qsum("da", 5, 8) / qsum("rev", 5, 8)
CX25 = FN.YDATA["y_capex"][1][2] / FN.YDATA["y_rev"][1][2]
OPX9 = sum(qsum(k, 5, 8) for k in ("sm", "td", "ga"))
OPX9P = sum(qsum(k, 1, 4) for k in ("sm", "td", "ga"))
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


SQ3 = FN.SRC["Q326"]
QKEYS_ORDER = ["rev", "cor", "amort", "ocor", "sm", "td", "ga", "opx", "oi", "intexp", "othinc", "pbt", "tax", "ni",
               "addc", "dcl", "cpay", "da", "sbc", "ocf", "capex", "fcf", "buyb", "dil"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW

sec("A. 日期、現價、股數與資產負債（DCF 規格 v1.1.4 第 3a 節取數規則）")
inp("data_date", "資料截止日（最新財報＝Q3'26，2026-10-20 發布；Q4'26 預計 2027-01-21 公布）", "日期", None, DATADATE, None, "Derived", "最新季度實績 Q3'26；2026-12-21 前無新季度實績（G14 第 5 點）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{FN.PXFILE} 價格日（Yahoo Finance 日線收盤）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "Q3'26 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "會計年度＝曆年")
inp("px", f"現價（NFLX，{PXD} 收盤，美元／股）", "美元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利；一拆十後）；單一來源", "0.00")
inp("sh_out", "流通股數（2026-09-30，10-Q 封面）", "百萬股", None, sg("sh_out")[1], None, "Verified", sg("sh_out")[5], "Q3 買回 63.9 百萬股；評價日之後的買回不計（現金與股數同一日）", "#,##0.0")
inp("opt_n", "流通在外選擇權（2026-09-30）", "百萬股", None, sg("opt_n")[1], None, "Verified", sg("opt_n")[5], "庫藏股法：假設全部價內", "#,##0.0")
inp("opt_k", "選擇權加權平均履約價", "美元", None, sg("opt_k")[1], None, "Verified", sg("opt_k")[5], "", "0.00")
inp("rsu_n", "流通在外限制型股票單位", "百萬股", None, sg("rsu_n")[1], None, "Verified", sg("rsu_n")[5], "", "#,##0.00")
inp("sh_val", "評價日股數（流通股＋選擇權庫藏股法增量＋RSU；低＝流通股、高＝流通股＋全部選擇權＋RSU）", "百萬股", sg("sh_out")[1], "=@sh_out@+@opt_n@*MAX(0,1-@opt_k@/@px@)+@rsu_n@",
    sg("sh_out")[1] + sg("opt_n")[1] + sg("rsu_n")[1], "Derived", "DCF 規格 v1.1.4 第 3a 節：取最接近完全攤薄的股數；選擇權以加權平均履約價、現價做庫藏股法（個別履約價分布未逐檔）",
    "Q3'26 完全稀釋加權股數 4,195（季內平均，含買回前股數，不用）", "#,##0.0")
inp("cash_c", "現金及約當現金（2026-09-30）", "百萬美元", None, sg("cash")[1], None, "Verified", sg("cash")[5], "", "#,##0.0")
inp("sti", "短期投資（2026-09-30）", "百萬美元", None, sg("sti")[1], None, "Verified", sg("sti")[5], "", "#,##0.0")
inp("debt_st", "短期債務（帳面）", "百萬美元", None, sg("debt_st")[1], None, "Verified", sg("debt_st")[5], "Q4 到期 1,000 已由 2026-07 發債預籌（現金內含）", "#,##0.0")
inp("debt_lt", "長期債務（帳面）", "百萬美元", None, sg("debt_lt")[1], None, "Verified", sg("debt_lt")[5], "", "#,##0.0")
inp("debt_adj", "發行成本與折價＋公允價值避險調整（加回＝本金口徑）", "百萬美元", None, sg("debt_adj")[1], None, "Verified", sg("debt_adj")[5], "公司非 GAAP 淨債務調節表", "#,##0.0")
inp("debt0", "有息債務合計（本金口徑＝短期＋長期＋調整）", "百萬美元", None, "=@debt_st@+@debt_lt@+@debt_adj@", None, "Derived", "上列三項相加；公司稱總債務 15.3B", "租賃負債不另扣（營業租賃成本已在營業費用內）；表外內容承諾 25.2B 屬未來營運支出，已在 FCFF 的內容現金支出內", "#,##0.0")

sec("B. 營收：四地區 × 付費會員 × 訂閱 ARM，加廣告（FY2026E 第四季由各地區 Q3'26 x 季節性推得）")
inp("h_q4", "Q4'26 各地區營收相對『Q3'26 x (Q4'25 ÷ Q3'25)』的調整", "%", -0.03, 0.0, 0.03, "Assumed", "規則：第四季＝最新季 x 上年同期季節性（不外推改善或惡化）；公司 Q4 營收指引 13,442（Interested-party，Recon 頁對照）", "", "0.0%")
inp("ad25", "廣告營收 FY2025（公司稱「超過 15 億美元」）", "百萬美元", None, sg("ad_2025")[1], None, "Interested-party", sg("ad_2025")[5] + "：" + sg("ad_2025")[4], "只給下限；用來把地區營收拆成訂閱與廣告", "#,##0")
inp("ad26", "廣告營收 FY2026E（公司 Q3'26 指引約 27 億美元）", "百萬美元", None, sg("ad_2026g")[1], None, "Interested-party", sg("ad_2026g")[5] + "：" + sg("ad_2026g")[4], "由約 30 億下修；FY2027 起依情境成長", "#,##0")
inp("adsh_ucan", "廣告營收地區占比：UCAN", "%", 0.50, 0.60, 0.70, "Assumed", "公司未揭露各地區廣告營收（未找到）；廣告層 2022 年起在 12 國上線，美國為最大廣告市場", "只影響地區內訂閱與廣告的拆分與 ARM，不影響合併營收", "0%")
inp("adsh_emea", "廣告營收地區占比：EMEA", "%", 0.15, 0.22, 0.30, "Assumed", "同上（英、法、德、西、義等）", "", "0%")
inp("adsh_latam", "廣告營收地區占比：LATAM", "%", 0.05, 0.10, 0.15, "Assumed", "同上（墨西哥、巴西）", "", "0%")
inp("adsh_apac", "廣告營收地區占比：APAC（＝1 − 其餘三區）", "%", None, "=1-@adsh_ucan@-@adsh_emea@-@adsh_latam@", None, "Derived", "上列三項的餘數（日本、韓國、澳洲）", "", "0%")
for r_, lo_, b_, hi_, s_ in (("ucan", 0.01, 0.03, 0.05, "FY2024 +11.9%（80.13→89.63）；UCAN 2025 營收 +15.6%，價格調升為主"),
                              ("emea", 0.06, 0.09, 0.12, "FY2024 +13.9%"), ("latam", 0.04, 0.08, 0.12, "FY2024 +15.9%"), ("apac", 0.10, 0.15, 0.20, "FY2024 +26.9%")):
    inp(f"mg25_{r_}", f"付費會員年增 FY2025：{RNAME[r_]}", "%", lo_, b_, hi_, "Assumed", f"公司 2025 年起停止揭露會員數（10-K FY2025）；{s_}；全球 2025 年底「超過 325M」（Interested-party，Recon 頁核對合計）", "會員數只決定 ARM 的拆法；地區營收為實績", "0.0%")
for r_, lo_, b_, hi_, s_ in (("ucan", 0.0, 0.02, 0.04, "Q3'26：美國流失率改善（Interested-party）"), ("emea", 0.03, 0.06, 0.09, "Q3'26 EMEA 營收 F/X 中性 +9%"),
                              ("latam", 0.03, 0.06, 0.09, "Q3'26 LATAM 營收 F/X 中性 +12%"), ("apac", 0.06, 0.10, 0.14, "Q3'26 印度付費淨增創單季新高（Interested-party）")):
    inp(f"mg26_{r_}", f"付費會員年增 FY2026：{RNAME[r_]}", "%", lo_, b_, hi_, "Assumed", f"未揭露；{s_}", "", "0.0%")
for r_, l27, b27, h27, l32, b32, h32 in (("ucan", 0.0, 0.015, 0.03, 0.0, 0.005, 0.015), ("emea", 0.02, 0.05, 0.07, 0.005, 0.02, 0.035),
                                         ("latam", 0.02, 0.05, 0.07, 0.01, 0.025, 0.04), ("apac", 0.04, 0.08, 0.11, 0.02, 0.04, 0.06)):
    inp(f"mg27_{r_}", f"付費會員年增 FY2027：{RNAME[r_]}（情境侵蝕前）", "%", l27, b27, h27, "Assumed", "無證據；滲透率由高（UCAN）到低（APAC）遞增；FY2027 起依情境再扣 AI 與短影音侵蝕（erm）", "", "0.0%")
    inp(f"mg32_{r_}", f"付費會員年增 FY2032：{RNAME[r_]}（FY2027 起線性；情境侵蝕前）", "%", l32, b32, h32, "Assumed", "無證據", "", "0.0%")
for r_, lo_, b_, hi_, s_ in (("ucan", 0.03, 0.06, 0.08, "2024 ARM 年增 +4%（Q4'24 17.26 美元）；2025–2026 營收成長多來自調價"), ("emea", 0.02, 0.05, 0.07, "Q4'24 ARM 11.11 美元、F/X 中性 +1%"),
                              ("latam", 0.03, 0.06, 0.09, "Q4'24 ARM 8.00 美元、F/X 中性 +18%（含高通膨國家調價）"), ("apac", 0.0, 0.03, 0.05, "Q4'24 ARM 7.34 美元、F/X 中性 −1%（印度等低價市場占比上升）")):
    inp(f"ag_{r_}", f"訂閱 ARM 年增（FY2027 起，美元、固定匯率）：{RNAME[r_]}（情境侵蝕前）", "%", lo_, b_, hi_, "Assumed", f"{s_}；Q3'26 公司稱 2026 調價反應與以往一致（Interested-party）", "依情境再扣 era", "0.0%")
inp("adg27_A", "情境 A：廣告營收年增 FY2027", "%", None, 0.40, None, "Assumed", "FY2026 約 +80%（15→27 億，Interested-party）；2027 年 3 月起廣告層再進 15 國；A＝程式化與量測功能如期", "", "0%")
inp("adg27_B", "情境 B：同上", "%", None, 0.30, None, "Assumed", "同上；基準＝成長減速", "", "0%")
inp("adg27_C", "情境 C：同上", "%", None, 0.18, None, "Assumed", "同上；C＝2026 年已出現的功能延遲持續（指引由 30 億下修到 27 億）", "", "0%")
inp("adg32_A", "情境 A：廣告營收年增 FY2032（FY2027 起線性）", "%", None, 0.15, None, "Assumed", "無證據", "", "0%")
inp("adg32_B", "情境 B：同上", "%", None, 0.12, None, "Assumed", "同上", "", "0%")
inp("adg32_C", "情境 C：同上", "%", None, 0.07, None, "Assumed", "同上", "", "0%")
inp("erm_A", "情境 A：AI 內容與短影音對會員年增的侵蝕（每年扣減，百分點）", "%", None, 0.0, None, "Assumed", "觀看時數 2025 年 +1.5%、2026 上半年 +2%（Interested-party）；A＝自製與授權內容守住時間占比", "侵蝕＝AI 生成內容讓內容供給暴增、使用者時間被短影音與 AI 內容分走", "0.0%")
inp("erm_B", "情境 B：同上", "%", None, 0.005, None, "Assumed", "同上；基準＝每年少 0.5 個百分點", "", "0.0%")
inp("erm_C", "情境 C：同上", "%", None, 0.015, None, "Assumed", "同上；C＝YouTube、短影音與 AI 內容持續分走時間", "", "0.0%")
inp("era_A", "情境 A：AI 內容與短影音對 ARM 年增的侵蝕（每年扣減，百分點）", "%", None, 0.0, None, "Assumed", "調價空間取決於使用時間占比；A＝調價能力不變", "", "0.0%")
inp("era_B", "情境 B：同上", "%", None, 0.005, None, "Assumed", "同上", "", "0.0%")
inp("era_C", "情境 C：同上", "%", None, 0.015, None, "Assumed", "同上；C＝調價頻率下降", "", "0.0%")

sec("C. 成本：內容攤銷（AI 節省與留存比例）、其他營收成本、營業費用；內容現金支出")
inp("amg26", "FY2026 內容攤銷年增（公司指引約 10%）", "%", 0.08, sg("g_amort26")[1], 0.12, "Interested-party", sg("g_amort26")[5] + "：" + sg("g_amort26")[4], "決定 Q4'26 攤銷＝FY2025 x (1＋本列) − 前三季實績", "0.0%")
inp("ocor_pct", "其他營收成本占營收（營收成本 − 內容攤銷；Q1'26–Q3'26）", "%", OCOR9 - 0.01, f"=(Q!M{Qr['cor']}-Q!M{Qr['amort']})/Q!M{Qr['rev']}", OCOR9 + 0.01, "Derived", "Q 頁前三季（串流交付、支付處理、廣告與其他）", "持平", "0.0%")
inp("opx_g9", "營業費用年增（Q1'26–Q3'26 對上年同期）", "%", None, f"=Q!M{Qr['opx']}/(Q!E{Qr['opx']}+Q!F{Qr['opx']}+Q!G{Qr['opx']})-1", None, "Derived", "Q 頁（銷售及行銷＋技術及開發＋一般及行政）", "Q4'26 營業費用＝Q4'25 x (1＋本列) x (1＋h_opx)", "0.0%")
inp("h_opx", "Q4'26 營業費用相對上列規則的調整", "%", -0.12, -0.07, 0.0, "Interested-party", "Q3 2026 股東信（2026-10-20）：Q4'26 營業利益指引 3,500 百萬美元、營業利益率 26.0%，2026 全年 31.5%；取 −7% 使 Q4'26 營業利益對齊指引（該指引已含裁員約 120bp）", "v0.2 起採用公司指引；高案 0%＝v0.1 的季節性外推（營業利益 3,278，比指引低 6.3%）；來源誘因：公司自訂指引", "0.0%")
inp("ci27", "內容攤銷占營收 FY2027（AI 節省前的基準強度）", "%", 0.32, 0.34, 0.36, "Assumed", "FY2023 42.1%、FY2024 39.2%、FY2025 36.3%（Hist 頁）、FY2026E 約 35%（PL 頁）：每年降 1–3 個百分點；公司稱每年提高利益率（Interested-party）", "", "0.0%")
inp("ci32", "內容攤銷占營收 FY2032（AI 節省前；FY2027 起線性）", "%", 0.27, 0.30, 0.33, "Assumed", "無證據；延續強度下降但幅度收斂", "", "0.0%")
inp("ais27", "GenAI 可節省的內容成本比例 FY2027", "%", 0.0, 0.01, 0.03, "Assumed", "公司稱 2026 年約 300 部作品使用 GenAI 工作流程，以更低成本交付（Interested-party，無金額）；Q1'26 收購 InterPositive", "AI 受益端：節省潛力（三情境相同）", "0.0%")
inp("ais32", "GenAI 可節省的內容成本比例 FY2032（FY2027 起線性）", "%", 0.03, 0.10, 0.20, "Assumed", "無證據；後期製作、特效、在地化先受益", "", "0.0%")
inp("kp_A", "情境 A：AI 內容成本節省留在公司手上的比例", "%", None, 0.60, None, "Assumed", "A＝規模與自製比例使節省多數留存", "其餘被同業同樣取得、再投入內容競爭或人才價格吃掉", "0%")
inp("kp_B", "情境 B：同上", "%", None, 0.35, None, "Assumed", "同上；基準＝約三分之一留存", "", "0%")
inp("kp_C", "情境 C：同上", "%", None, 0.10, None, "Assumed", "同上；C＝節省幾乎全被競爭抵銷", "", "0%")
inp("opx32", "營業費用占營收 FY2032（由 FY2026E 線性）", "%", 0.15, 0.165, 0.19, "Assumed", "FY2025 19.0%、Q1'26–Q3'26 18.8%（Q 頁）；Q4'26 裁員（Interested-party）", "銷售及行銷＋技術及開發＋一般及行政", "0.0%")
inp("g_ratio", "內容現金支出 ÷ 內容攤銷 FY2026E（公司指引約 1.1 倍）", "倍", 1.05, sg("g_ratio")[1], 1.15, "Interested-party", sg("g_ratio")[5] + "：" + sg("g_ratio")[4], "Q4'26 內容現金支出＝本列 x FY2026E 攤銷 − 前三季實績", "0.00")
inp("rt27", "內容現金支出 ÷ 內容攤銷 FY2027", "倍", 1.03, 1.08, 1.13, "Assumed", "FY2024 1.11、FY2025 1.08（Hist 頁）；公司 2026 指引約 1.1（Interested-party）", "大於 1＝內容資產仍在增加（現金先付、攤銷後認）", "0.00")
inp("rt32", "內容現金支出 ÷ 內容攤銷 FY2032（FY2027 起線性）", "倍", 1.0, 1.04, 1.08, "Assumed", "無證據；內容支出成長放緩後比率向 1 收斂", "", "0.00")
inp("sbc_pct", "股份基礎薪酬占營收（近四季；DCF 計為費用）", "%", None, f"=Q!N{Qr['sbc']}/Q!N{Qr['rev']}", None, "Derived", "Q 頁近四季", "營業利益已含（GAAP）；低於 15%，G13 延伸期收斂不適用；Recon 頁另列加回讀數", "0.00%")
inp("da_pct", "非內容折舊攤銷占營收（Q1'26–Q3'26）", "%", None, f"=Q!M{Qr['da']}/Q!M{Qr['rev']}", None, "Derived", "Q 頁前三季", "持平", "0.00%")
inp("cx_pct", "資本支出占營收（FY2027 起）", "%", 0.01, 0.016, 0.025, "Assumed", "FY2025 1.5%、Q1'26–Q3'26 1.8%（Q 頁；含新建製片設施）", "", "0.0%")
inp("capex_q4", "資本支出 Q4'26（含不動產交易）", "百萬美元", 300, 800, 1300, "Assumed", "Q3'26 278.8（Q 頁）；公司稱 FCF 指引由約 125 億降到約 120 億主因 Q4 不動產交易（Interested-party；金額與性質未揭露）", "", "#,##0")

sec("E. 損益與現金流（比率參數基準＝持平於最近實績；G2 第 3 條）")
inp("y_cash", "現金收益率（EPS 用）", "%", 0.025, 0.035, 0.045, "Assumed", "利息及其他收入 Q2'26 51.7、Q3'26 43.0（含匯兌）÷ 現金約 8,200 年化約 2.3%；美國短期利率約 4%", "只進 EPS，不進 FCFF", "0.0%")
inp("int_q", "利息費用（Q3'26 單季）", "百萬美元", None, f"=Q!K{Qr['intexp']}", None, "Derived", "Q 頁；Q1'26 含過渡貸款費用，不用", "", "#,##0.0")
inp("fin_net", "營業外淨額（年；現金收益 − 利息費用；不預測匯兌與一次性收入）", "百萬美元", None, "=@y_cash@*(@cash_c@+@sti@)-4*@int_q@", None, "Derived", "上列", "只進損益與 EPS，不進 FCFF", "#,##0")
inp("tax", "稅率", "%", 0.125, 0.15, 0.21, "Assumed", "有效稅率 FY2023 12.9%、FY2024 12.6%、FY2025 13.7%、Q1'26–Q3'26 17.3%（Hist、Q 頁；含終止費）；美國法定 21%", "", "0.0%")
inp("wc_k", "營運資金增加占營收增量", "%", -0.03, 0.0, 0.03, "Assumed", "訂閱制預收（遞延營收 1,780）與內容負債另列；其他營運資金變動近年互有正負", "", "0%")
inp("dps0", "每股股利（Netflix 不發股利）", "美元", None, 0, None, "Verified", FN.SRC["10K25"] + "（10-K：未曾宣告現金股利）", "收支關卡的股利項為 0", "0.00")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（美國 10 年期公債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）")
inp("beta_raw", "β 原始值（StockAnalysis 5 年）", "倍", None, sg("beta_ss")[1], None, "Verified", sg("beta_ss")[5] + "（" + sg("beta_ss")[3] + "）", "第二來源未取得（未找到）", "0.00")
inp("beta", "β（Blume 調整＝0.67 x 原始＋0.33；低／高＝∓0.30）", "倍", 1.095, "=0.67*@beta_raw@+0.33", 1.695, "Derived", "上列 Blume 調整；區間對齊 docs/plan/自算產業β_20261105.md 的 ∓0.3 規則", "", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差", "%", 0.005, 0.01, 0.02, "Assumed", "公司為投資級發行人（2026-07 發行 10 億美元債）；票據殖利率未逐檔查證", "", "0.0%")
inp("g_tv", "永續成長率（美元名目）", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 規格第 3 節預設 3%（2–4%）", "", "0.0%")
inp("rm_ps", "相對倍數 PS 讀數（歷史相對 PS 中位）", "倍", None, RMG["ps_reading"], None, "Derived", "software_ai/data/relmult_hist/out/netflix.json：ps_reading（窗口 20 季，同業 5 家）", "", "0.000")
inp("rm_psgh", "相對倍數 PSG 歷史中位（未乘成長比）", "倍", None, RMG["psg_stats"]["median"], None, "Derived", "同上：psg_stats.median", "", "0.000")
for k_, lab_ in (("pfg_dis27", "Disney FY2027E（10 月制）"), ("pfg_dis28", "Disney FY2028E（10 月制）"), ("pfg_spot", "Spotify FY2027E（曆年，歐元）"), ("pfg_googl", "Alphabet FY2027E（曆年）"),
                 ("pfg_meta", "Meta FY2027E（曆年）"), ("pfg_ttwo27", "Take-Two FY2027E（4 月制）"), ("pfg_ttwo28", "Take-Two FY2028E（4 月制）")):
    inp(k_, f"同業前瞻營收年增（共識）：{lab_}", "%", None, sg(k_)[1], None, "Interested-party", sg(k_)[5] + "：" + sg(k_)[4], "賣方預估；只用於下列同業中位前瞻年增", "0.0%")
_pf = sorted([0.75 * sg("pfg_dis27")[1] + 0.25 * sg("pfg_dis28")[1], sg("pfg_spot")[1], sg("pfg_googl")[1], sg("pfg_meta")[1], 0.25 * sg("pfg_ttwo27")[1] + 0.75 * sg("pfg_ttwo28")[1]])
inp("rm_pg", "同業中位前瞻營收年增（FY2027E＝曆年 2027；非曆年者依與 2027 年重疊月數加權：Disney 9／12 x FY2027E＋3／12 x FY2028E、Take-Two 3／12 x FY2027E＋9／12 x FY2028E）；低／高＝五家排序第 2／第 4 位", "%", _pf[1],
    "=MEDIAN(9/12*@pfg_dis27@+3/12*@pfg_dis28@,@pfg_spot@,@pfg_googl@,@pfg_meta@,3/12*@pfg_ttwo27@+9/12*@pfg_ttwo28@)", _pf[3], "Derived",
    "上列 StockAnalysis forecast 頁共識（2026-12-21 擷取）；分子＝本公司模型情境 B FY2027E 營收年增，同為曆年 2027（規格「本公司 NTM ÷ 同業 NTM」）",
    f"v0.1 初版用同業 TTM 中位 {RMG['growth_ratio']['peer_median_g']:.1%}（{RMG['growth_ratio']['quarter']}），與分子期間不一致，Sens 另列", "0.0%")
# v0.2（2026-12-24；規格第 5 節第 3 條）：相對倍數夾在近 20 季相對 P/S 的最低與最高之間；敏感度區間同樣不超出（v0.1 高案 4.749 來自 PSG 序列極端值）。
inp("rm_pslo", "相對倍數下界：近 20 季相對 P/S 最低", "倍", None, RMG["ps_stats"]["min"], None, "Derived", "software_ai/data/relmult_hist/out/netflix.json：ps_stats.min", "規格第 5 節第 3 條", "0.000")
inp("rm_pshi", "相對倍數上界：近 20 季相對 P/S 最高", "倍", None, RMG["ps_stats"]["max"], None, "Derived", "software_ai/data/relmult_hist/out/netflix.json：ps_stats.max", "規格第 5 節第 3 條", "0.000")
inp("rel_raw", "相對倍數（未夾歷史區間）＝√（PS 讀數 x PSG 歷史中位 x 模型情境 B FY2027E 營收年增 ÷ 同業中位前瞻年增）", "倍", None, "=SQRT(@rm_ps@*@rm_psgh@*(PL!G{REVB}/PL!F{REVB}-1)/@rm_pg@)", None, "Derived", "規格 docs/plan/歷史相對倍數_PS與PSG.md 第 2、5 節", "成長比兩邊同為曆年 2027；本公司成長與 DCF 同一個數", "0.000")
inp("rel_adj", "同業倍數相對調整：相對倍數（歷史 PS 讀數與前瞻 PSG 讀數幾何平均，夾在近 20 季相對 P/S 最低至最高之間）", "倍", max(RMG["sens"]["low"], RMG["ps_stats"]["min"]), "=MAX(@rm_pslo@,MIN(@rm_pshi@,@rel_raw@))", min(RMG["sens"]["high"], RMG["ps_stats"]["max"]), "Derived",
    "software_ai/data/relmult_hist/out/netflix.json；規格 docs/plan/歷史相對倍數_PS與PSG.md 第 5 節；PSG 成長比兩邊皆用前瞻（曆年 2027）成長（README 決策紀錄）", f"資料庫 geo_base（TTM 成長比）＝{RMG['geo_base']:.3f}，Sens 另列；低／高＝資料庫敏感度區間夾在歷史最低與最高內", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（低案：資料庫最近一季中位）", "倍", _dbm, _pb, None, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；低案改取資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；預設、可撤回", "三情境企業價值皆為正時不影響數值", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("mem25", "公司說法：2025 年底付費會員「超過 325M」", "百萬", None, sg("mem_2025")[1], None, "Interested-party", sg("mem_2025")[5], "只用於 Recon 頁核對 mg25 合計，不進模型", "#,##0")
inp("g_q4rev", "公司指引：Q4'26 營收", "百萬美元", None, sg("g_q4rev")[1], None, "Interested-party", sg("g_q4rev")[5], "只作對照，不進模型", "#,##0")
inp("g_q4oi", "公司指引：Q4'26 營業利益", "百萬美元", None, sg("g_q4oi")[1], None, "Interested-party", sg("g_q4oi")[5], "只作對照，不進模型", "#,##0")
inp("g_fcf26", "公司指引：FY2026 自由現金流", "百萬美元", None, sg("g_fcf26")[1], None, "Interested-party", sg("g_fcf26")[5], "只作對照，不進模型", "#,##0")
inp("cons_tp", "市場共識目標價", "美元", None, sg("cons_tp")[1], None, "Interested-party", sg("cons_tp")[5] + "：" + sg("cons_tp")[4], "來源誘因：賣方預估；只作對照，不進模型", "0.00")
inp("cons_rev26", "市場共識 FY2026 營收", "百萬美元", None, sg("cons_rev26")[1], None, "Interested-party", sg("cons_rev26")[5], "只作對照", "#,##0")
inp("cons_rev27", "市場共識 FY2027 營收", "百萬美元", None, sg("cons_rev27")[1], None, "Interested-party", sg("cons_rev27")[5], "只作對照", "#,##0")
inp("cons_eps27", "市場共識 FY2027 EPS", "美元", None, sg("cons_eps27")[1], None, "Interested-party", sg("cons_eps27")[5], "口徑未標明；只作對照", "0.00")

NAMES_SCN = {"adg27_A", "adg27_B", "adg27_C", "adg32_A", "adg32_B", "adg32_C", "erm_A", "erm_B", "erm_C", "era_A", "era_B", "era_C", "kp_A", "kp_B", "kp_C", "tpw_A", "tpw_B", "tpw_C"}
SENS_SKIP = set()
SENS_NOMODEL = {"cons_tp", "cons_rev26", "cons_rev27", "cons_eps27", "mem25", "g_q4rev", "g_q4oi", "g_fcf26", "rm_ps", "rm_psgh", "beta_raw", "rm_pslo", "rm_pshi", "rel_raw"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_netflix.py（寫出 data/facts_netflix.csv）、data/research_netflix.md。金額百萬美元（US GAAP），會計年度＝曆年；股數已按 2025-11-14 一拆十調整。Tokenomics：不適用（見 README）。", None)
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因／說明"]):
    put(IN, f"{L(j+1)}3", h, BOLD, HDR)
r = 4
for row in IN_ROWS:
    if row[0] == "#":
        r += 1
        continue
    INR[row[0]] = r
    r += 1

SEGK = ["ucan", "emea", "latam", "apac", "srev"]
SGR = {k: 4 + i for i, k in enumerate(SEGK)}
PL_REVB = {}   # 由 PL 區塊填入情境 B 合併營收列號


def rsub(v):
    if not isinstance(v, str): return v
    return re.sub(r"@(\w+)@", lambda m: f"E{INR[m.group(1)]}", v)


IN_LAST = 0
IN_FIX = []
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
        if isf and "{REVB}" in v: IN_FIX.append(f"{col}{r}")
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
for k, lab, unit, kA, kB, kC, fm in (("scn_adg27", "廣告營收年增 FY2027", "%", "adg27_A", "adg27_B", "adg27_C", "0%"),
                                      ("scn_adg32", "廣告營收年增 FY2032", "%", "adg32_A", "adg32_B", "adg32_C", "0%"),
                                      ("scn_erm", "AI 與短影音對會員年增的侵蝕（百分點／年）", "%", "erm_A", "erm_B", "erm_C", "0.0%"),
                                      ("scn_era", "AI 與短影音對 ARM 年增的侵蝕（百分點／年）", "%", "era_A", "era_B", "era_C", "0.0%"),
                                      ("scn_kp", "AI 內容成本節省留存比例", "%", "kp_A", "kp_B", "kp_C", "0%"),
                                      ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在廣告成長、AI 與短影音侵蝕（會員、ARM）與 AI 內容成本節省留存分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14; IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁：合併季度
# =====================================================================================
Q = S["Q"]
put(Q, "A1", "Q — 歷史事實（Netflix 股東信財務報表，SEC 8-K 附件 99.1；逐列來源。百萬美元，US GAAP）", BOLD)
put(Q, "A2", "季別＝曆年季（Q4'24＝2024-12 季 … Q3'26＝2026-09 季）。L＝FY2025（Q1'25–Q4'25）、M＝Q1'26–Q3'26 實績、N＝近四季（Q4'25–Q3'26）、O＝Q4'26 預測（Seg 頁與 In 頁）、P＝FY2026E（M＋O）。"
         "其他營收成本＝營收成本 − 內容攤銷；營業費用＝銷售及行銷＋技術及開發＋一般及行政；內容現金支出＝內容資產增加 − 內容負債變動（Derived）。全文逐列見 data/facts_netflix.csv。", None)
QH = ["鍵", "指標", "單位"] + [f"{q}（{e}）" for q, e in zip(FN.QS, FN.QEND)] + ["FY2025", "Q1'26–Q3'26", "近四季", "Q4'26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}   # D..K
cD, cE, cF, cG, cH, cI, cJ, cK = (L(4 + i) for i in range(8))
QLAB2 = {"ocor": "其他營收成本（＝營收成本 − 內容攤銷；Derived）", "opx": "營業費用（＝銷售及行銷＋技術及開發＋一般及行政；Derived）",
         "cpay": "內容現金支出（＝內容資產增加 − 內容負債變動；Derived）", "fcf": "自由現金流（＝營業現金流 − 資本支出；Derived，同公司定義）"}
DERQ = {"ocor": lambda c: f"={c}{QROW['cor']}-{c}{QROW['amort']}", "opx": lambda c: f"={c}{QROW['sm']}+{c}{QROW['td']}+{c}{QROW['ga']}",
        "cpay": lambda c: f"={c}{QROW['addc']}-{c}{QROW['dcl']}", "fcf": lambda c: f"={c}{QROW['ocf']}-{c}{QROW['capex']}"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k)); put(Q, f"C{rr}", "百萬股" if k == "dil" else "百萬美元")
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            put(Q, f"{QC[q]}{rr}", v, BLUE, None, "#,##0.0")
    else:
        for q in FN.QS:
            put(Q, f"{QC[q]}{rr}", DERQ[k](QC[q]), None, None, "#,##0.0")
    if k != "dil":
        put(Q, f"L{rr}", f"=SUM({cE}{rr}:{cH}{rr})", None, None, "#,##0.0")
        put(Q, f"M{rr}", f"=SUM({cI}{rr}:{cK}{rr})", None, None, "#,##0.0")
        put(Q, f"N{rr}", f"=SUM({cH}{rr}:{cK}{rr})", None, None, "#,##0.0")
        put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0.0")
    tag = "Derived" if k in DERQ else "Verified"
    put(Q, f"Q{rr}", tag)
    put(Q, f"R{rr}", "由上列 Derived" if tag == "Derived" else FN.SRC["Q326"] + "（各季取該季或下一季股東信三個月欄；網址見 facts_netflix.csv）")
O_ = lambda k: f"O{QROW[k]}"
QSR = QROW["dil"] + 3
put(Q, f"A{QSR}", "單點事實（facts_netflix.py 的 SINGLE；數值＝D 欄）", BOLD)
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
# Seg 頁：地區營收（季度實績）與 Q4'26E
# =====================================================================================
SE_ = S["Seg"]
RQ = FN.RQS
put(SE_, "A1", "Seg — 報告地區營收（UCAN、EMEA、LATAM、APAC；百萬美元，含廣告與避險損益）。C–M＝Q1'24–Q3'26 季度實績，N＝FY2024、O＝FY2025、P＝Q1'26–Q3'26、Q＝Q4'25÷Q3'25 季節性、R＝Q4'26E、S＝FY2026E", BOLD)
put(SE_, "A2", "Q4'26E 規則：各地區＝Q3'26 x (Q4'25 ÷ Q3'25) x (1＋h_q4)（最新季 x 上年同期季節性）。公司自 2025 年起停止揭露各地區會員數與 ARM，只揭露地區營收。")
SH = ["鍵", "項目"] + [f"{q}" for q in RQ] + ["FY2024", "FY2025", "Q1'26–Q3'26", "Q4÷Q3 季節性（2025）", "Q4'26E", "FY2026E", "標記", "來源"]
for j, h in enumerate(SH):
    put(SE_, f"{L(j+1)}3", h, BOLD, HDR)
RC = {q: L(3 + i) for i, q in enumerate(RQ)}   # C..M
for k in SEGK:
    rr = SGR[k]
    put(SE_, f"A{rr}", k); put(SE_, f"B{rr}", FN.REGLAB[k] + " 營收" if k in FN.REG else "合併營收（地區合計）")
    if k in FN.REG:
        for q, v in zip(RQ, FN.REG[k]):
            put(SE_, f"{RC[q]}{rr}", v, BLUE, None, "#,##0.0")
        put(SE_, f"T{rr}", "Verified"); put(SE_, f"U{rr}", FN.SRC["Q326"] + "；" + FN.SRC["Q425"])
        put(SE_, f"Q{rr}", f"=J{rr}/I{rr}-1", None, None, "0.0%")
        put(SE_, f"R{rr}", f"=M{rr}*(1+Q{rr})*(1+{I('h_q4')})", None, None, "#,##0.0")
    else:
        for c in [RC[q] for q in RQ] + ["R"]:
            put(SE_, f"{c}{rr}", "=" + "+".join(f"{c}{SGR[x]}" for x in REGS), None, None, "#,##0.0")
        put(SE_, f"T{rr}", "Derived")
    put(SE_, f"N{rr}", f"=SUM(C{rr}:F{rr})", None, None, "#,##0.0")
    put(SE_, f"O{rr}", f"=SUM(G{rr}:J{rr})", None, None, "#,##0.0")
    put(SE_, f"P{rr}", f"=SUM(K{rr}:M{rr})", None, None, "#,##0.0")
    put(SE_, f"S{rr}", f"=P{rr}+R{rr}", None, None, "#,##0.0")
rr = SGR["srev"] + 2
SEGCHK = rr
put(SE_, f"A{rr}", "檢查：地區合計 − Q 頁合併營收（Q4'24–Q3'26 各季）")
for q, qc in zip(RQ[3:], [cD, cE, cF, cG, cH, cI, cJ, cK]):
    put(SE_, f"{RC[q]}{rr}", f"={RC[q]}{SGR['srev']}-Q!{qc}{QROW['rev']}", None, None, "0.000")
rr += 1
SEG_EB_CHK = rr
put(SE_, f"A{rr}", "檢查：FY2024 地區合計 − Hist 頁 FY2024 營收；FY2025 地區合計 − Hist 頁 FY2025 營收")
put(SE_, f"N{rr}", f"=N{SGR['srev']}-Hist!D4", None, None, "0.000"); put(SE_, f"O{rr}", f"=O{SGR['srev']}-Hist!E4", None, None, "0.000")
SE_.column_dimensions["B"].width = 40
# Q 頁 Q4'26 預測（O 欄）
put(Q, O_("rev"), f"=Seg!R{SGR['srev']}", None, None, "#,##0.0")
put(Q, O_("amort"), f"=Hist!E{{AMORTROW}}*(1+{I('amg26')})-M{QROW['amort']}", None, None, "#,##0.0")
put(Q, O_("ocor"), f"={I('ocor_pct')}*{O_('rev')}", None, None, "#,##0.0")
put(Q, O_("cor"), f"={O_('amort')}+{O_('ocor')}", None, None, "#,##0.0")
put(Q, O_("opx"), f"={cH}{QROW['opx']}*(1+{I('opx_g9')})*(1+{I('h_opx')})", None, None, "#,##0.0")
put(Q, O_("oi"), f"={O_('rev')}-{O_('cor')}-{O_('opx')}", None, None, "#,##0.0")
put(Q, O_("intexp"), f"={I('int_q')}", None, None, "#,##0.0")
put(Q, O_("othinc"), f"={I('y_cash')}*({I('cash_c')}+{I('sti')})/4", None, None, "#,##0.0")
put(Q, O_("pbt"), f"={O_('oi')}-{O_('intexp')}+{O_('othinc')}", None, None, "#,##0.0")
put(Q, O_("tax"), f"=MAX(0,{O_('pbt')})*{I('tax')}", None, None, "#,##0.0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "#,##0.0")
put(Q, O_("cpay"), f"={I('g_ratio')}*P{QROW['amort']}-M{QROW['cpay']}", None, None, "#,##0.0")
put(Q, O_("da"), f"={cK}{QROW['da']}", None, None, "#,##0.0")
put(Q, O_("sbc"), f"={cK}{QROW['sbc']}", None, None, "#,##0.0")
put(Q, O_("capex"), f"={I('capex_q4')}", None, None, "#,##0.0")
put(Q, O_("fcf"), f"={O_('ni')}+{O_('amort')}-{O_('cpay')}+{O_('da')}+{O_('sbc')}-{O_('capex')}", None, None, "#,##0.0")
for k in ("sm", "td", "ga", "addc", "dcl", "ocf", "buyb"):
    Q[f"O{QROW[k]}"].value = None; Q[f"P{QROW[k]}"].value = None
put(Q, f"S{QROW['fcf']}", "Q4'26E 自由現金流＝淨利＋內容攤銷 − 內容現金支出＋非內容折舊＋股份薪酬 − 資本支出（不含營運資金變動；對照公司 FY2026 指引約 12.0B）")

# =====================================================================================
# Hist 頁：年度歷史（FY2023–FY2025）
# =====================================================================================
HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2023–FY2025；曆年；百萬美元，US GAAP）。取自 Q4'24、Q4'25 股東信（年度欄）；地區營收見 Seg 頁", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬美元")
    for j, v in enumerate(vals):
        put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0.0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", "Netflix Q4'24、Q4'25 股東信（SEC 8-K 附件 99.1）年度欄")
    rr += 1
put(HS, "H3", "來源誘因", BOLD, HDR)
for k, lab, fn in (("y_ocor", "其他營收成本（＝營收成本 − 內容攤銷；Derived）", lambda c: f"={c}{HR_['y_cor']}-{c}{HR_['y_amort']}"),
                   ("y_opx", "營業費用（Derived）", lambda c: f"={c}{HR_['y_sm']}+{c}{HR_['y_td']}+{c}{HR_['y_ga']}"),
                   ("y_cpay", "內容現金支出（＝內容資產增加 − 內容負債變動；Derived）", lambda c: f"={c}{HR_['y_addc']}-{c}{HR_['y_dcl']}"),
                   ("y_ratio", "內容現金支出 ÷ 內容攤銷（Derived）", lambda c: f"={c}{HR_['y_cpay']}/{c}{HR_['y_amort']}"),
                   ("y_ci", "內容攤銷占營收（Derived）", lambda c: f"={c}{HR_['y_amort']}/{c}{HR_['y_rev']}"),
                   ("y_fcf", "自由現金流（＝營業現金流 − 資本支出；Derived）", lambda c: f"={c}{HR_['y_ocf']}-{c}{HR_['y_capex']}"),
                   ("y_etr", "有效稅率（Derived）", lambda c: f"={c}{HR_['y_tax']}/{c}{HR_['y_pbt']}")):
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "倍" if k == "y_ratio" else ("%" if k in ("y_ci", "y_etr") else "百萬美元"))
    for c in "CDE":
        put(HS, f"{c}{rr}", fn(c), None, None, "0.00" if k == "y_ratio" else ("0.0%" if k in ("y_ci", "y_etr") else "#,##0.0"))
    put(HS, f"F{rr}", "Derived")
    rr += 1
put(HS, f"A{rr}", "檢查：營收 − 營收成本 − 營業費用 − 營業利益（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_rev']}-{c}{HR_['y_cor']}-{c}{HR_['y_opx']}-{c}{HR_['y_oi']}", None, None, "0.000")
HCHK1 = rr
rr += 1
put(HS, f"A{rr}", "檢查：FY2025 營收 − Q 頁四季加總")
put(HS, f"E{rr}", f"=E{HR_['y_rev']}-Q!L{QROW['rev']}", None, None, "0.000")
HCHK2 = rr
HS.column_dimensions["A"].width = 56
Q[O_("amort")].value = Q[O_("amort")].value.replace("{AMORTROW}", str(HR_["y_amort"]))

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（百萬美元；三情境 A／B／C；FY2023A–FY2025A 合併實績，FY2026E＝前三季實績＋第四季預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組：地區營收＝訂閱營收＋分攤廣告；訂閱營收＝平均付費會員 x 訂閱 ARM x 12；會員年增＝地區路徑 − 情境侵蝕（erm）、ARM 年增＝地區 ARM 年增 − 情境侵蝕（era）；廣告營收依情境成長。"
             "內容攤銷＝營收 x 基準內容強度 x (1 − GenAI 可節省比例 x 情境留存比例)；內容現金支出＝攤銷 x 現金÷攤銷比率（另列，FCFF 用現金支出）。其他營收成本與營業費用占營收。"
             "AI 淨效果＝留存的內容成本節省 − 侵蝕造成的訂閱營收損失 x 貢獻率（1 − 其他營收成本率；內容成本視為固定）。FY2023A–FY2025A 只列合併實績與地區營收；會員 FY2025、FY2026 為 Assumed（公司停止揭露），ARM 由地區營收推得（Derived）。", None)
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


BLOCK = []
for r_ in REGS:
    BLOCK += [f"mem_{r_}", f"arm_{r_}", f"sub_{r_}", f"ad_{r_}", r_]
BLOCK += ["mem", "sub", "ad", "rev", "chk_seg", "chk_sub", "ci", "ais", "amort", "ai_kept", "ocor", "opx_r", "opx", "oi", "om", "ebit", "sbc",
          "ratio", "cpay", "cnt", "da", "capex", "fac", "ero_loss", "ai_net", "cor", "gp", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {}
for r_ in REGS:
    n_ = RNAME[r_]
    LABEL[f"mem_{r_}"] = (f"{n_} 付費會員（期末；FY2025 起 Assumed）", "百萬")
    LABEL[f"arm_{r_}"] = (f"{n_} 訂閱 ARM（美元／月；不含廣告）", "美元")
    LABEL[f"sub_{r_}"] = (f"{n_} 訂閱收入", "百萬美元")
    LABEL[f"ad_{r_}"] = (f"{n_} 分攤廣告收入", "百萬美元")
    LABEL[r_] = (FN.REGLAB[r_] + " 營收", "百萬美元")
LABEL.update({"mem": ("付費會員合計（期末）", "百萬"), "sub": ("訂閱營收合計", "百萬美元"), "ad": ("廣告營收", "百萬美元"), "rev": ("合併營收", "百萬美元"),
              "chk_seg": ("檢查：地區合計 − 合併營收", "百萬美元"), "chk_sub": ("檢查：訂閱＋廣告 − 地區合計", "百萬美元"),
              "ci": ("基準內容強度（AI 節省前的內容攤銷占營收）", "%"), "ais": ("GenAI 可節省的內容成本比例", "%"),
              "amort": ("內容攤銷（＝營收 x 基準強度 x (1 − 可節省比例 x 留存比例)）", "百萬美元"), "ai_kept": ("其中留存的 AI 內容成本節省", "百萬美元"),
              "ocor": ("其他營收成本", "百萬美元"), "opx_r": ("營業費用占營收", "%"), "opx": ("營業費用（銷售及行銷＋技術及開發＋一般及行政）", "百萬美元"),
              "oi": ("營業利益（US GAAP；含股份薪酬）", "百萬美元"), "om": ("營業利益率", "%"), "ebit": ("EBIT（DCF 用＝營業利益；股份薪酬計為費用）", "百萬美元"),
              "sbc": ("股份基礎薪酬（營業利益內含；加回對照用）", "百萬美元"), "ratio": ("內容現金支出 ÷ 內容攤銷", "倍"),
              "cpay": ("內容現金支出", "百萬美元"), "cnt": ("內容現金調整（＝攤銷 − 現金支出；負＝現金支出大於攤銷）", "百萬美元"),
              "da": ("非內容折舊攤銷", "百萬美元"), "capex": ("資本支出（購置物業及設備）", "百萬美元"),
              "fac": ("侵蝕累積係數（無侵蝕訂閱營收 ÷ 實際）", "倍"), "ero_loss": ("AI 與短影音侵蝕造成的訂閱營收損失", "百萬美元"),
              "ai_net": ("AI 淨效果（營業利益層：留存節省 − 侵蝕損失 x 貢獻率）", "百萬美元"),
              "cor": ("營收成本（內容攤銷＋其他營收成本）", "百萬美元"), "gp": ("毛利", "百萬美元"),
              "nonop": ("營業外淨額（實績年含 Q1'26 終止費 2,800；預測年＝In 頁 fin_net）", "百萬美元"), "pbt": ("稅前利益", "百萬美元"),
              "tax": ("所得稅", "百萬美元"), "ni": ("稅後淨利", "百萬美元"), "eps": ("EPS（淨利 ÷ 評價日股數，美元／股；不預測買回）", "美元")})
PCT = {"om", "ci", "ais", "opx_r"}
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
SEGY = {0: None, 1: "N", 2: "O", 3: "S"}
for s in "ABC":
    R = PR[s]
    for j in range(10):
        c = CL[j]; p = CL[j - 1] if j else None
        f = {}
        if j < 3:
            hc = "CDE"[j]
            f["rev"] = f"={HY(hc, 'y_rev')}"; f["amort"] = f"={HY(hc, 'y_amort')}"; f["ocor"] = f"={HY(hc, 'y_ocor')}"; f["opx"] = f"={HY(hc, 'y_opx')}"
            f["oi"] = f"={HY(hc, 'y_oi')}"; f["sbc"] = f"={HY(hc, 'y_sbc')}"; f["cpay"] = f"={HY(hc, 'y_cpay')}"; f["da"] = f"={HY(hc, 'y_da')}"; f["capex"] = f"={HY(hc, 'y_capex')}"
            f["nonop"] = f"={HY(hc, 'y_oth')}-{HY(hc, 'y_int')}"; f["pbt"] = f"={HY(hc, 'y_pbt')}"; f["tax"] = f"={HY(hc, 'y_tax')}"; f["ni"] = f"={HY(hc, 'y_ni')}"
            f["ci"] = f"={c}{R['amort']}/{c}{R['rev']}"
            if j == 0:
                for r_ in REGS: f[f"mem_{r_}"] = FN.MEM[r_][0]
            if j == 1:
                for r_ in REGS: f[f"mem_{r_}"] = FN.MEM[r_][1]
            if j >= 1:
                sc = SEGY[j]
                for r_ in REGS:
                    f[r_] = f"=Seg!{sc}{SGR[r_]}"
            if j == 2:
                f["ad"] = f"={I('ad25')}"
                for r_ in REGS:
                    f[f"mem_{r_}"] = f"={p}{R['mem_' + r_]}*(1+{I('mg25_' + r_)})"
            if j == 1:
                f["ad"] = 0
        else:
            if j == 3:
                f["rev"] = f"=Q!P{QROW['rev']}"; f["amort"] = f"=Q!P{QROW['amort']}"; f["ocor"] = f"=Q!P{QROW['ocor']}"; f["opx"] = f"=Q!P{QROW['opx']}"
                f["oi"] = f"=Q!P{QROW['oi']}"; f["sbc"] = f"=Q!P{QROW['sbc']}"; f["cpay"] = f"=Q!P{QROW['cpay']}"; f["da"] = f"=Q!P{QROW['da']}"; f["capex"] = f"=Q!P{QROW['capex']}"
                f["nonop"] = f"=Q!P{QROW['othinc']}-Q!P{QROW['intexp']}"; f["tax"] = f"=Q!P{QROW['tax']}"
                f["ad"] = f"={I('ad26')}"
                f["ci"] = f"={c}{R['amort']}/{c}{R['rev']}"
                for r_ in REGS:
                    f[r_] = f"=Seg!S{SGR[r_]}"
                    f[f"mem_{r_}"] = f"={p}{R['mem_' + r_]}*(1+{I('mg26_' + r_)})"
                f["fac"] = 1
            else:
                for r_ in REGS:
                    f[f"mem_{r_}"] = f"={p}{R['mem_' + r_]}*(1+{path('mg27_' + r_, 'mg32_' + r_, c)}-{scn(s, 'erm')})"
                    f[f"arm_{r_}"] = f"={p}{R['arm_' + r_]}*(1+{I('ag_' + r_)}-{scn(s, 'era')})"
                    f[f"sub_{r_}"] = f"=({p}{R['mem_' + r_]}+{c}{R['mem_' + r_]})/2*{c}{R['arm_' + r_]}*12"
                    f[r_] = f"={c}{R['sub_' + r_]}+{c}{R['ad_' + r_]}"
                f["ad"] = f"={p}{R['ad']}*(1+{scn(s, 'adg27')}+({scn(s, 'adg32')}-{scn(s, 'adg27')})*{c}${CR})"
                f["rev"] = f"={c}{R['sub']}+{c}{R['ad']}"
                f["ci"] = f"={path('ci27', 'ci32', c)}"
                f["ais"] = f"={path('ais27', 'ais32', c)}"
                f["amort"] = f"={c}{R['rev']}*{c}{R['ci']}*(1-{c}{R['ais']}*{scn(s, 'kp')})"
                f["ai_kept"] = f"={c}{R['rev']}*{c}{R['ci']}*{c}{R['ais']}*{scn(s, 'kp')}"
                f["ocor"] = f"={I('ocor_pct')}*{c}{R['rev']}"
                f["opx_r"] = f"=$F{R['opx_r']}+({I('opx32')}-$F{R['opx_r']})*{c}${TR}/6"
                f["opx"] = f"={c}{R['rev']}*{c}{R['opx_r']}"
                f["oi"] = f"={c}{R['rev']}-{c}{R['amort']}-{c}{R['ocor']}-{c}{R['opx']}"
                f["sbc"] = f"={I('sbc_pct')}*{c}{R['rev']}"
                f["ratio"] = f"={path('rt27', 'rt32', c)}"
                f["cpay"] = f"={c}{R['amort']}*{c}{R['ratio']}"
                f["da"] = f"={I('da_pct')}*{c}{R['rev']}"
                f["capex"] = f"={I('cx_pct')}*{c}{R['rev']}"
                f["nonop"] = f"={I('fin_net')}"
                f["tax"] = f"=MAX(0,{c}{R['pbt']})*{I('tax')}"
                f["fac"] = f"={p}{R['fac']}*(1+{scn(s, 'erm')})*(1+{scn(s, 'era')})"
                f["ero_loss"] = f"={c}{R['sub']}*({c}{R['fac']}-1)"
                f["ai_net"] = f"={c}{R['ai_kept']}-{c}{R['ero_loss']}*(1-{I('ocor_pct')})"
            f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"
            f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
            f["eps"] = f"={c}{R['ni']}/{I('sh_val')}"
            f["opx_r"] = f.get("opx_r") or f"={c}{R['opx']}/{c}{R['rev']}"
        # 地區分攤廣告、訂閱營收、ARM（實績年與 FY2026E：由地區營收推得）
        if 2 <= j <= 3:
            for r_ in REGS:
                f[f"ad_{r_}"] = f"={c}{R['ad']}*{I('adsh_' + r_)}"
                f[f"sub_{r_}"] = f"={c}{R[r_]}-{c}{R['ad_' + r_]}"
                f[f"arm_{r_}"] = f"={c}{R['sub_' + r_]}/(({p}{R['mem_' + r_]}+{c}{R['mem_' + r_]})/2)/12"
        elif j == 1:
            for r_ in REGS:
                f[f"ad_{r_}"] = 0
                f[f"sub_{r_}"] = f"={c}{R[r_]}"
                f[f"arm_{r_}"] = f"={c}{R['sub_' + r_]}/(({p}{R['mem_' + r_]}+{c}{R['mem_' + r_]})/2)/12"
        elif j > 3:
            for r_ in REGS:
                f[f"ad_{r_}"] = f"={c}{R['ad']}*{I('adsh_' + r_)}"
        if j >= 1:
            f["mem"] = "=" + "+".join(f"{c}{R['mem_' + r_]}" for r_ in REGS)
            f["sub"] = "=" + "+".join(f"{c}{R['sub_' + r_]}" for r_ in REGS)
            f["chk_seg"] = "=" + "+".join(f"{c}{R[r_]}" for r_ in REGS) + f"-{c}{R['rev']}"
            f["chk_sub"] = f"={c}{R['sub']}+{c}{R['ad']}-(" + "+".join(f"{c}{R[r_]}" for r_ in REGS) + ")"
        else:
            f["mem"] = "=" + "+".join(f"{c}{R['mem_' + r_]}" for r_ in REGS)
        f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        f["ebit"] = f"={c}{R['oi']}"
        f["cor"] = f"={c}{R['amort']}+{c}{R['ocor']}"
        f["gp"] = f"={c}{R['rev']}-{c}{R['cor']}"
        f["cnt"] = f"={c}{R['amort']}-{c}{R['cpay']}"
        if j <= 3:
            f["ratio"] = f"={c}{R['cpay']}/{c}{R['amort']}"
            if j < 3: f["opx_r"] = f"={c}{R['opx']}/{c}{R['rev']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = "0.0%" if k in PCT else ("0.00" if (k.startswith("arm_") or k in ("ratio", "fac", "eps")) else "#,##0.0")
PL_REVB["B"] = PR["B"]["rev"]
for ref in IN_FIX:
    IN[ref].value = IN[ref].value.replace("{REVB}", str(PR["B"]["rev"]))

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
           ("cogs", "營業成本（營收成本，含內容攤銷）", "百萬美元", lambda c, j: f"={c}{RB['cor']}"), ("gp", "毛利", "百萬美元", lambda c, j: f"={c}{RB['gp']}"), ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
           ("opx", "營業費用", "百萬美元", lambda c, j: f"={c}{RB['opx']}"), ("oi", "營業利益", "百萬美元", lambda c, j: f"={c}{RB['oi']}"),
           ("opm", "營業利益率", "%", lambda c, j: f"={c}{{oi}}/{c}{{rev}}"),
           ("oth", "其他收入（營業外淨額）", "百萬美元", lambda c, j: f"={c}{RB['nonop']}"), ("pti", "稅前利益", "百萬美元", lambda c, j: f"={c}{RB['pbt']}"),
           ("tax", "所得稅", "百萬美元", lambda c, j: f"={c}{RB['tax']}"),
           ("ni", "稅後淨利（合計）", "百萬美元", lambda c, j: f"={c}{RB['ni']}"), ("nia", "稅後淨利（歸屬母公司）", "百萬美元", lambda c, j: f"={c}{RB['ni']}"),
           ("nm", "淨利率", "%", lambda c, j: f"={c}{{ni}}/{c}{{rev}}"),
           ("eps", "EPS（淨利 ÷ 評價日股數，美元／股；FY2023A–FY2025A 未列，實績稀釋 EPS 見 Q 頁與股東信）", "美元", lambda c, j: (f"={c}{RB['eps']}" if j >= 3 else None))]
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
put(PL, f"A{row}", "標準損益表口徑：US GAAP 合併；FY2026E 淨利含 Q1'26 華納兄弟交易終止費 2,800（營業外、一次性），預測年不預測。營業費用＝銷售及行銷＋技術及開發＋一般及行政。EPS＝淨利 ÷ 評價日股數（不預測買回，實際 EPS 會因買回較高）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × FY2024A–FY2032E；差額，百萬美元）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[1:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：子線合計 − 分部（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_sub']})" for c in CL[1:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋非內容折舊 − 資本支出 − 營運資金增加 ＋（內容攤銷 − 內容現金支出）；股份薪酬已計為費用、不加回；虧損年度不認列稅盾）", BOLD)
put(DC, "A2", "金額百萬美元。期中折現；FY2026 只計評價日（2026-09-30）之後的第四季 stub（Q 頁 O 欄：營業利益、折舊、內容攤銷與現金支出、In 頁 Q4 資本支出）。內容攤銷已在 EBIT 內扣除，FCFF 加回攤銷、扣內容現金支出，所以內容以現金計。NOPAT＝EBIT − MAX(0, EBIT) x 稅率（DCF 規格 v1.1）。收支關卡取全年 FCFF。", None)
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
    for k, lab in (("oi", "EBIT（營業利益；股份薪酬計為費用；不含利息與一次性收入）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) × 稅率（虧損年度不認列稅盾）"), ("da", "＋非內容折舊攤銷"), ("cnt", "＋內容攤銷 − 內容現金支出"),
                   ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2026 第四季 stub FCFF（Q4 EBIT 稅後 ＋ 折舊 ＋ 攤銷 − 內容現金支出 − Q4 資本支出）"), ("pv", "FCFF 現值（FY2026 取 stub）"), ("int", "稅後淨利息（只算有息債務利息 x 稅前負債成本 x (1 − 稅率)；未計現金利息收入，故偏保守）"),
                   ("div", "股利（Netflix 不發股利＝每股股利 x 流通股數）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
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
        put(DC, f"{c}{rows['cnt']}", f"=PL!{c}{R['cnt']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['capex']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}+{c}{rows['cnt']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        if j == 3:
            put(DC, f"{c}{rows['stub']}", f"=Q!O{QROW['oi']}-MAX(0,Q!O{QROW['oi']})*{I('tax')}+Q!O{QROW['da']}+Q!O{QROW['amort']}-Q!O{QROW['cpay']}-Q!O{QROW['capex']}", None, None, "#,##0.0")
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
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub；FY2026 含前三季實績期間，內容以現金支出計）；股利＝0（Netflix 不發股利）；買回屬可裁量，不計入。稅後淨利息只算有息債務利息，未計現金利息收入，故偏保守。")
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
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），評價日 2026-09-30，推到目標時點。股權橋＝EV＋現金及短期投資 − 有息債務（本金口徑）。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），除以評價日股數（不加淨現金）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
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
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋現金及短期投資（2026-09-30）"),
               ("debt", "− 有息債務（本金口徑）"), ("eqv", "股權價值"), ("shv", "每股價值（美元，評價日）"), ("shvf", "加權用每股價值（美元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（美元；現金 − 債務）"), ("dcf12", "DCF 情境價值推到 12 個月後（美元；加權用每股價值 x (1+ke) − 股利）"),
               ("tvck", "終值假設是否自洽（DCF 規格 v1.1 檢查列）：終端年（FY2032）EBIT 為正且情境企業價值排序 A≥B≥C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 股數（G6，與 PS／PSG 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（歷史 PS 與前瞻 PSG 幾何平均）"),
               ("ttm_el", "目標日在 FY2027 內已過比例（TTM＝比例 x FY2027E ＋ (1 − 比例) x FY2026E）"), ("rel", "相對倍數（歷史 PS 與前瞻 PSG 幾何平均，Derived）")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
VR["sh"] = r
for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"]):
    put(V, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k, lab in (("ttm_t", "目標時點 TTM 營收（百萬美元）"), ("ps_eq", "主腿股權價值＝主腿倍數 x TTM 營收（百萬美元）"), ("ps_ps", "主腿每股價值（美元，目標時點）＝Comparable 主腿")):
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
for k, lab in (("own_ps", "本公司現行 P/S（現價 x 流通股〔基本，10-Q 封面〕÷ 近四季營收；與同業 P/S 及歷史相對倍數庫同為基本股數口徑）"), ("own_ratio", "本公司現行倍數 ÷ 同業中位數"), ("own_rerate", "隱含重估（Comparable 目標價 ÷ 現價 − 1）"),
               ("own_pe", "本公司現行本益比（現價 ÷ 情境 B FY2027E EPS）"),
               ("rm_geo", "歷史相對倍數資料庫 geo_base（TTM 成長比；PS 與 PSG 兩讀數幾何平均；Derived）"), ("rm_ps", "　PS 讀數（歷史相對中位）"), ("rm_psg", "　PSG 讀數（歷史相對中位 x TTM 成長比；資料庫）"),
               ("rm_g", f"　TTM 成長比（本公司 ÷ 同業中位的 TTM 營收年增；取 {RMG['growth_ratio']['quarter']} 季，同業 {RMG['growth_ratio']['n_peers']} 家：{'、'.join(RMG['growth_ratio']['peers_used'])}）"), ("rm_cg", f"　本公司 TTM 營收年增（{RMG['growth_ratio']['quarter']}）"), ("rm_pg", "　同業中位 TTM 營收年增"), ("rm_div", "　兩讀數差異（相對；資料庫）"),
               ("rm_fg", "　本版前瞻成長比（模型情境 B FY2027E 營收年增 ÷ 同業中位前瞻〔曆年 2027〕年增，In 頁 rm_pg）"), ("rm_fpsg", "　本版前瞻 PSG 讀數（PSG 歷史中位 x 前瞻成長比）")):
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
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（營業利益層：留存的 AI 內容成本節省 − 侵蝕損失 x 貢獻率）FY2032E：A／B／C（百萬美元）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "留存的 AI 內容成本節省 FY2032E：A／B／C（百萬美元）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E：情境 A − 情境 C（百萬美元）"); r += 1
VR["kl_B"] = r; put(V, f"A{r}", "AI 與短影音侵蝕造成的訂閱營收損失 FY2032E：A／B／C（百萬美元）"); r += 1
VR["kn_B"] = r; put(V, f"A{r}", "FY2032E 營業利益率：A／B／C"); r += 1
VR["ai_ref"] = r; put(V, f"A{r}", "會員與廣告：FY2032E 付費會員合計（B＝百萬，情境 B）、廣告營收（C＝百萬美元，情境 B）、廣告占營收（D）"); r += 1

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
Tyrs = f"(({I('tp_date')}-{I('val_date')})/365)"
put(V, f"B{VR['rel']}", f"={I('rel_adj')}", None, None, "0.00")
put(V, f"B{VR['ps_med']}", f"={I('ps_med_in')}", None, None, "0.00")
put(V, f"C{VR['ps_med']}", f"=MEDIAN(B{VR['peers'][list(PSP['peers'])[0]]}:B{VR['peer_end']})", None, None, "0.00")
put(V, f"D{VR['ps_med']}", f'=IF(ABS(C{VR["ps_med"]}-B{VR["ps_med"]})<0.005,"核對：與同業表中位一致","核對：不一致（低案覆寫或表內更動）")')
put(V, f"B{VR['ps_x']}", f"=B{VR['ps_med']}*B{VR['rel']}", None, None, "0.000")
put(V, f"B{VR['ttm_el']}", f"=({I('tp_date')}-{I('fye26')})/365", None, None, "0.000")
NONOP_KEYS = ("ncash", "debt")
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
    put(V, f"{c}{VR['ncash']}", f"={I('cash_c')}+{I('sti')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-{I('debt0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{nsum}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['eqv']}/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['shvf']}", f"=({c}{VR['evf']}+{nsum})/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['nonop_ps']}", f"=({nsum})/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shvf']}*(1+$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{CL[4]}{R['rev']}+(1-$B${VR['ttm_el']})*PL!{CL[3]}{R['rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{I('sh_out')}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_kept']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl_B']}", f"=PL!{CL[9]}{R['ero_loss']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kn_B']}", f"=PL!{CL[9]}{R['om']}", None, None, "0.0%")
_ebt = [f"PL!{CL[9]}{PR[s]['ebit']}" for s in "ABC"]
put(V, f"B{VR['tvck']}", f'=IF(AND({_ebt[0]}>0,{_ebt[1]}>0,{_ebt[2]}>0,B{VR["ev"]}>=C{VR["ev"]},C{VR["ev"]}>=D{VR["ev"]}),"自洽","終值假設不自洽：該情境 DCF 不作估值依據")')
put(V, f"B{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['mem']}", None, None, "#,##0")
put(V, f"C{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['ad']}", None, None, "#,##0")
put(V, f"D{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['ad']}/PL!{CL[9]}{PR['B']['rev']}", None, None, "0.0%")
put(V, f"B{VR['own_ps']}", f"={I('px')}*{I('sh_out')}/Q!N{QROW['rev']}", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['own_pe']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['px']}/PL!{CL[4]}{PR['B']['eps']})", None, None, "0.0")
for k_, v_, f_ in (("rm_geo", RMG["geo_base"], "0.000"), ("rm_ps", RMG["ps_reading"], "0.000"), ("rm_psg", RMG["psg_reading"], "0.000"), ("rm_g", RMG["growth_ratio"]["value"], "0.000"),
                   ("rm_cg", RMG["growth_ratio"]["company_g"], "0.0%"), ("rm_pg", RMG["growth_ratio"]["peer_median_g"], "0.0%"), ("rm_div", RMG["divergence"], "0.0%")):
    put(V, f"B{VR[k_]}", v_, BLUE, None, f_)
put(V, f"B{VR['rm_fg']}", f"=(PL!G{PR['B']['rev']}/PL!F{PR['B']['rev']}-1)/{I('rm_pg')}", None, None, "0.000")
put(V, f"B{VR['rm_fpsg']}", f"={I('rm_psgh')}*B{VR['rm_fg']}", None, None, "0.000")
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
notes = {"tpdcf": "三情境 DCF 推到目標時點（無股利），依權重 25／50／25 加權", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 基本流通股數；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"NFLX {PXD} 收盤（Yahoo Finance 日線，單一來源）", "cons": "StockAnalysis 2026-12-11：52 位分析師平均；只作對照",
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
for k, lab in (("px", "現價（美元）"), ("eqt", "現價隱含股權價值（百萬美元）"), ("evr", "現價隱含企業價值 EV（扣現金及短期投資，加有息債務）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 EBIT 利益率"), ("m0", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"), ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬美元）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-{I('cash_c')}-{I('sti')}+{I('debt0')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RBd['rev']}*(1-{I('tax')})+DCF!{c}{DB['da']}+DCF!{c}{DB['cnt']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['wc']})*DCF!{c}$7")
    parts.append(f"({m})*PL!{CL[9]}{RBd['rev']}*(1-{I('tax')})*(1+Val!$B${VR['g']})*(1-Val!$B${VR['g']}/Val!$B${VR['ronic']})/(Val!$B${VR['wacc']}-Val!$B${VR['g']})*DCF!{CL[9]}$7*(1+Val!$B${VR['wacc']})^(-0.5)")
    return "+".join(parts)


put(RV, f"B{RVR['ev0']}", "=" + ev_expr("0"), None, None, "#,##0")
put(RV, f"B{RVR['ev1']}", "=" + ev_expr("1"), None, None, "#,##0")
put(RV, f"B{RVR['m1']}", f"=(B{RVR['evr']}-B{RVR['ev0']})/(B{RVR['ev1']}-B{RVR['ev0']})", None, None, "0.0%")
put(RV, f"B{RVR['m0']}", "=AVERAGE(" + ",".join(f"PL!{c}{RBd['ebit']}/PL!{c}{RBd['rev']}" for c in yrs_c) + ")", None, None, "0.0%")
put(RV, f"B{RVR['sps']}", f"=B{RVR['px']}/Val!C{VR['ps_ps']}", None, None, "0.00")
put(RV, f"B{RVR['smul']}", f"=B{RVR['px']}*{I('sh_out')}/Val!C{VR['ttm_t']}", None, None, "0.00")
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
put(RC_, "A2", "公司指引（Q3'26 股東信，2026-10-20）：Q4'26 營收 13,442、營業利益率 26.0%（含裁員約 120bp）；FY2026 營收約 51.1B、營業利益率 31.5%、自由現金流約 12.0B、廣告營收約 2.7B、內容現金÷攤銷約 1.1 倍。共識：StockAnalysis 2026-12-11。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "指引或共識", "差距（模型 ÷ 對照 − 1）", "說明"]):
    put(RC_, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, yr, mod, cons, note, fm in (("q4rev", "Q4'26 營收", "Q4'26E", f"=Q!O{QROW['rev']}", f"={I('g_q4rev')}", "對照公司指引（Interested-party）", "#,##0.0"),
                                        ("q4oi", "Q4'26 營業利益", "Q4'26E", f"=Q!O{QROW['oi']}", f"={I('g_q4oi')}", "對照公司指引；指引含裁員費用約 160", "#,##0.0"),
                                        ("rev26", "合併營收", "FY2026E", f"=PL!{CL[3]}{RBd['rev']}", f"={I('cons_rev26')}", "共識：StockAnalysis 平均", "#,##0.0"),
                                        ("fcf26", "自由現金流（營業現金流 − 資本支出；Q4 不含營運資金變動）", "FY2026E", f"=Q!M{QROW['fcf']}+Q!O{QROW['fcf']}", f"={I('g_fcf26')}", "對照公司指引約 12.0B", "#,##0.0"),
                                        ("rev27", "合併營收", "FY2027E", f"=PL!{CL[4]}{RBd['rev']}", f"={I('cons_rev27')}", "共識：StockAnalysis 摘要框", "#,##0.0"),
                                        ("eps27", "EPS（美元／股）", "FY2027E", f"=PL!{CL[4]}{RBd['eps']}", f"={I('cons_eps27')}", "模型以評價日股數、不預測買回；共識含買回，口徑不同", "0.00"),
                                        ("mem25", "付費會員合計（2025 年底；mg25 推得）", "FY2025", f"=PL!{CL[2]}{RBd['mem']}", f"={I('mem25')}", "公司稱「超過 325M」：模型合計應大於 325", "#,##0.0")):
    RCR[k] = r
    put(RC_, f"A{r}", lab); put(RC_, f"B{r}", yr)
    put(RC_, f"C{r}", mod, None, None, fm)
    put(RC_, f"D{r}", cons, None, None, fm); put(RC_, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    put(RC_, f"F{r}", note)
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
RCR["arm"] = r
put(RC_, f"A{r}", "FY2026E 推得訂閱 ARM（美元／月，情境 B）vs Q4'24 最後一次揭露 ARM（含廣告）", BOLD)
for c_, h_ in zip("CDEFGH", ("FY2026E 訂閱 ARM（Derived，不含廣告）", "Q4'24 ARM（Verified，含廣告）", "差距（口徑不同）", "說明", "FY2026E 含廣告 ARM（Derived，同口徑）", "同口徑差距")):
    put(RC_, f"{c_}{r}", h_, BOLD)
r += 1
for r_ in REGS:
    put(RC_, f"A{r}", f"{RNAME[r_]}"); put(RC_, f"C{r}", f"=PL!{CL[3]}{RBd['arm_' + r_]}", None, None, "0.00"); put(RC_, f"D{r}", FN.MEM[r_][2], BLUE, None, "0.00")
    put(RC_, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%")
    put(RC_, f"F{r}", "口徑差異：C 欄訂閱 ARM 已扣分攤廣告（模型 ARM＝訂閱營收 ÷ 平均會員 ÷ 12），D 欄公司揭露的 ARM 含廣告；同口徑比較看 G、H 欄（地區營收 ÷ 平均會員 ÷ 12）。兩年累計、美元計價含匯率；會員為 Assumed")
    put(RC_, f"G{r}", f"=PL!{CL[3]}{RBd[r_]}/((PL!{CL[2]}{RBd['mem_' + r_]}+PL!{CL[3]}{RBd['mem_' + r_]})/2)/12", None, None, "0.00")
    put(RC_, f"H{r}", f"=G{r}/D{r}-1", None, None, "0.0%")
    r += 1
r += 1
RCR["tpc"] = r
put(RC_, f"A{r}", "目標價對照（Interested-party，賣方預估）", BOLD); r += 1
put(RC_, f"A{r}", "共識平均目標價（StockAnalysis 2026-12-11）"); put(RC_, f"D{r}", f"={I('cons_tp')}", None, None, "0.00"); put(RC_, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC_, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC_, f"F{r}", "52 位分析師；中位 81.50、低 57、高 126")
r += 2
RCR["rv"] = r
put(RC_, f"A{r}", "整本重算反解（G2 第 9 條）：主導變數需變到多少，加權目標價才等於現價", BOLD); r += 1
SOL = (SENS or {}).get("solve")
RCR["solve_key"] = r
put(RC_, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC_, f"C{r}", SOL["label"] if SOL else "待 sens_netflix.py 反解"); put(RC_, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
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
    put(RC_, f"{c_}{SB['d12']}", f"={c_}{SB['shv']}*(1+Val!$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
put(RC_, f"E{SB['pv']}", "股票薪酬加回＝占營收比 x 營收，加到 FCFF（FY2026 取第四季約四分之一年）；永續價值同比例")
RCR["sbc_tp"] = r
put(RC_, f"A{r}", "DCF 目標價（股票薪酬加回，情境加權）"); put(RC_, f"B{r}", f"={I('tpw_A')}*B{SB['d12']}+{I('tpw_B')}*C{SB['d12']}+{I('tpw_C')}*D{SB['d12']}", None, None, "0.00"); put(RC_, f"E{r}", "對照：標準 DCF 目標價見 Val 頁；不進加權目標價"); r += 1
RCR["sbc_tp2"] = r
put(RC_, f"A{r}", "加權目標價（以加回後 DCF 代入，診斷對照）"); put(RC_, f"B{r}", f"={I('w_dcf')}*B{RCR['sbc_tp']}+(1-{I('w_dcf')})*Val!B{VR['tpcomp']}", None, None, "0.00"); put(RC_, f"E{r}", "只作對照"); r += 2
# ---- Val 頁 DCF↔Comparable 落差分解（G12 第 3 條；全部公式，須在 Recon 的 SB 列號定案後寫入）----
_ttm = f"C{VR['ttm_t']}"
_sh = I('sh_val')
_shb = I('sh_out')   # P/S 主腿的每股換算用基本流通股（規格第 5 節第 1 條）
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
put(RC_, f"A{r}", "未找到：2025 年起各地區會員數與 ARM、各地區廣告營收、GenAI 節省的內容成本金額、Q4 不動產交易金額、第二個 β 來源、FY2028 共識（見研究包）。")
RC_.column_dimensions["A"].width = 70; RC_.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。組合案另列：侵蝕組合案（情境 B 侵蝕改用情境 C 值）、完整侵蝕案（再加成本率不下降）、AI 留存組合案、相對倍數的其他讀法與停在現行水準。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "收支關卡 B（五年，百萬美元）", "DCF 目標價", "投資建議"]):
    put(SE, f"{L(j+1)}3", h, BOLD, HDR)
SENS_DEF = []
for row_ in IN_ROWS:
    if row_[0] == "#": continue
    k, lab, unit, lo, base, hi = row_[:6]
    if k in NAMES_SCN or k in SENS_SKIP or k in SENS_NOMODEL: continue
    for side, v in (("低", lo), ("高", hi)):
        if v is None or (not isinstance(base, str) and base == v): continue
        if isinstance(v, str): continue
        SENS_DEF.append((k, side, {k: v}, lab, f"基準 → {v}"))
SENS_DEF.append(("rel_adj,ttm", "高", {"rel_adj": RMG["geo_base"]}, "相對倍數改用資料庫 geo_base（PSG 成長比用 TTM；方法規格原讀法）", f"rel_adj＝{RMG['geo_base']:.3f}"))
SENS_DEF.append(("rm_pg,ttm", "高", {"rm_pg": RMG["growth_ratio"]["peer_median_g"]}, f"同業成長改用 TTM 中位（{RMG['growth_ratio']['quarter']}；分子仍為前瞻 FY2027E，v0.1 初版口徑不一致的讀法）", f"rm_pg＝{RMG['growth_ratio']['peer_median_g']:.4f}"))
SENS_DEF.append(("rel_adj,ps_only", "低", {"rel_adj": RMG["sens"]["ps_only"]}, "相對倍數只用 PS 讀數（歷史相對中位）", f"rel_adj＝{RMG['sens']['ps_only']:.3f}"))
SENS_DEF.append(("rel_adj,psg_only", "高", {"rel_adj": RMG["sens"]["psg_only"]}, "相對倍數只用 PSG 讀數（資料庫 TTM 成長比）", f"rel_adj＝{RMG['sens']['psg_only']:.3f}"))
SENS_DEF.append(("rel_adj,one", "低", {"rel_adj": 1.0}, "相對倍數＝1.00（G16 第 3 節第 5 條診斷案）", "rel_adj＝1.000"))
_own = PSP["own_ps"] / PSP["peer_median_ps"]
SENS_DEF.append(("rel_adj,own", "低", {"rel_adj": round(_own, 6)}, "相對倍數停在現行水準（本公司現行 P/S ÷ 同業中位），溢價沒有回來", f"rel_adj＝{_own:.3f}"))
SENS_DEF.append(("ero_cost_bear", "低", {"erm_B": 0.015, "era_B": 0.015, "ci32": 0.33, "opx32": 0.19}, "完整侵蝕案：情境 B 的會員與 ARM 侵蝕改用 C 值，且內容強度 33%、營業費用率 19%（利益率不再擴張）", "erm_B、era_B＝C 值；ci32＝0.33、opx32＝0.19"))
SENS_DEF.append(("ero_bear", "低", {"erm_B": 0.015, "era_B": 0.015}, "侵蝕組合案：情境 B 的會員與 ARM 侵蝕改用情境 C 值（erm_B＝era_B＝0.015）", "erm_B、era_B＝C 值"))
SENS_DEF.append(("ai_keep_bull", "高", {"kp_B": 0.60, "ais32": 0.20}, "AI 組合案：情境 B 留存比例改用 A 值且 FY2032 節省潛力取高值（kp_B＝0.60、ais32＝0.20）", "kp_B＝0.60、ais32＝0.20"))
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
    put(SE, f"G{r}", "重算值（sens_netflix.py）" if cs else "未重算")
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
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_netflix.py；現價與 rf 不入指紋，每週換價不觸發 STALE）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
_nd = dict(num_inputs)
fp_val = sum(((i_ % 7) + 1) * _nd[k][4] for i_, k in _fpk)
BUILD_ID = "netflix-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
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
put(RD, "A1", FX("Netflix（NFLX）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), "（本版未預設投資觀點；Tokenomics：不適用）"))
put(RD, "A2", ("方向未定（兩讀數評等不同級距，並列見 A51）。" if DIR_UNDET else "") + f"v0.2 要點（{BUILDDATE.isoformat()}）：(1) Q4'26 營業費用改為對齊公司指引（營業利益 3,500、全年營業利益率 31.5%），v0.1 的外推比指引低 6.3%；(2) Comparable 每股改除以基本流通股；(3) 相對倍數與它的敏感度區間夾在近 20 季相對 P/S 的最低與最高之內；(4) 新增完整侵蝕案與「相對倍數停在現行水準」案；(5) 世界盃 2030、2034 年美國轉播權（2026-12-18 確認，媒體報導約 40 億美元）付款時程未揭露，未進數字。樣板＝阿里巴巴（版面、檢查與流程），訂閱營收拆法參照 Adobe、內容與 IP 參照任天堂；依 G16 規則與 DCF 標準規格 v1.1.4。會計年度＝曆年：FY2026E＝前三季實績（Q1'26–Q3'26）＋第四季預測。"
              f"市場輸入建置時讀資料檔：NFLX {PXD} 收盤（Yahoo Finance）、美國 10 年期公債 {RF['value']:.2%}（{RF['date']}，{RF['tag']}）、同業中位 P/S 取 {PXD} 現價口徑（{len(PSP['peers'])} 家）、歷史相對倍數方法 v2（PS 讀數 {RMG['ps_reading']:.3f}；PSG 成長比兩邊皆用前瞻曆年 2027 營收年增：本公司模型情境 B、同業 StockAnalysis 共識中位，見 README.md 決策紀錄）。"
              "營收拆四個報告地區（UCAN、EMEA、LATAM、APAC）× 付費會員 × 訂閱 ARM，加廣告；內容攤銷與內容現金支出分開（FCFF 以現金支出計）。DCF（標準 FCFF）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%。")
put(RD, "A3", FX("命題（營運因果）：(1) 對上投資主軸——軟體地圖「內容、串流與 IP」次產業，AI 方向「分歧」：AI 生成內容讓製作成本下降（受益；公司稱 2026 年約 300 部作品用 GenAI 工作流程、以更低成本交付，Interested-party），但也讓內容供給暴增、使用者時間被短影音與 AI 內容分走（侵蝕；觀看時數 2025 年只 +1.5%、2026 上半年 +2%）。"
              "核心問題：會員與 ARM 成長能否延續（營收年增由 2025 年 16% 降到 Q3'26 的 12%）、廣告層能否放大（2026 年廣告指引由約 30 億下修到約 27 億美元），以及 AI 降低內容成本有多少留在公司手上。"
              "(2) 市場定價：現價隱含 FY2028–FY2032 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0%"), "，模型情境 B 平均 ", T0(f"RevDCF!B{RVR['m0']}", "0%"), "；現行 P/S 是同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍，市值由 2025-06 高點約 5,700 億美元降到約 2,500 億。(3) 會員與 ARM 成長、侵蝕幅度、AI 節省與留存比例皆為 [Assumed]。"))
put(RD, "A4", FX("核心問題的數字：FY2032E AI 淨效果（營業利益層：留存的內容成本節省 − 侵蝕損失 x 貢獻率）三情境 ", T0(Vv("ai_B"), "#,##0"), "／", T0(Vv("ai_B", "C"), "#,##0"), "／", T0(Vv("ai_B", "D"), "#,##0"),
                 " 百萬美元；其中留存節省 ", T0(Vv("ai_net"), "#,##0"), "／", T0(Vv("ai_net", "C"), "#,##0"), "／", T0(Vv("ai_net", "D"), "#,##0"), "、侵蝕造成的訂閱營收損失 ",
                 T0(Vv("kl_B"), "#,##0"), "／", T0(Vv("kl_B", "C"), "#,##0"), "／", T0(Vv("kl_B", "D"), "#,##0"), "；FY2032E 營業利益率 ", T0(Vv("kn_B"), "0.0%"), "／", T0(Vv("kn_B", "C"), "0.0%"), "／", T0(Vv("kn_B", "D"), "0.0%"),
                 "；情境 B FY2032E 付費會員約 ", T0(Vv("ai_ref"), "#,##0"), " 百萬、廣告營收 ", T0(Vv("ai_ref", "C"), "#,##0"), " 百萬美元（占營收 ", T0(Vv("ai_ref", "D"), "0.0%"), "）。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 美元（NFLX，",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤）；" + ("方向未定：只用 PS 讀數時評等不同（見 A51）；" if DIR_UNDET else "") + "收支合計（FY2026–FY2030，情境 B）", T0(Vv("gate_B"), "#,##0"), " 百萬美元（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（美元）；市場共識目標價 ", T0(Vv("cons"), "0.00"), " 美元（Interested-party，對照）。"))
put(RD, "A7", FX("觀察二：現價隱含企業價值 ", T0(f"RevDCF!B{RVR['evr']}", "#,##0"), " 百萬美元，隱含 FY2028–FY2032 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，模型情境 B 為 ",
                 T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "；WACC ", T0(Vv("wacc"), "0.00%"), "（美國無風險利率 ", T0(I("rf"), "0.00%"), "、β ", T0(I("beta"), "0.00"), "），永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"), "。"))
put(RD, "A8", FX("觀察三（內容）：情境 B 內容攤銷占營收 FY2025A ", T0(f"PL!{CL[2]}{PB_['ci']}", "0.0%"), " → FY2026E ", T0(f"PL!{CL[3]}{PB_['ci']}", "0.0%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['amort']}/PL!{CL[9]}{PB_['rev']}", "0.0%"),
                 "；內容現金支出 FY2026E ", T0(f"PL!{CL[3]}{PB_['cpay']}", "#,##0"), "（攤銷的 ", T0(f"PL!{CL[3]}{PB_['ratio']}", "0.00"), " 倍）、FY2032E ", T0(f"PL!{CL[9]}{PB_['cpay']}", "#,##0"), " 百萬美元；營業利益率 FY2026E ",
                 T0(f"PL!{CL[3]}{PB_['om']}", "0.0%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['om']}", "0.0%"), "。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 美元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"),
                 "；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍；Comparable 假設回到 ", T0(Vv("rel"), "0.00"), " 倍。"))
put(RD, "A10", FX("觀察五（成長）：情境 B 營收年增 FY2026E ", T0(f"PL!{CL[3]}{IX['yoy']}", "0.0%"), "、FY2027E ", T0(f"PL!{CL[4]}{IX['yoy']}", "0.0%"), "、FY2032E ", T0(f"PL!{CL[9]}{IX['yoy']}", "0.0%"),
                  "；FY2027E 營收 ", T0(f"Recon!C{RCR['rev27']}", "#,##0"), " 百萬美元，對共識 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "；Q4'26E 營收對公司指引 ", T0(f"Recon!E{RCR['q4rev']}", "+0.0%;-0.0%"), "、營業利益對指引 ", T0(f"Recon!E{RCR['q4oi']}", "+0.0%;-0.0%"), "。"))
put(RD, "A11", FX(("方向未定。" if DIR_UNDET else ""), "橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）；DCF ", T0(Vv("tpdcf"), "0.00"), "、Comparable ", T0(Vv("tpcomp"), "0.00"),
                  " 美元。會員與 ARM 成長、侵蝕、廣告成長、AI 節省與留存、內容強度與永續成長率為 Assumed。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，美元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "＋槓桿項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含淨債務每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "；P/S 主腿不加）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "）。"))
put(RD, "A13", "情境分化依據：A／B／C 只在廣告營收成長（FY2027 40%／30%／18%、FY2032 15%／12%／7%）、AI 與短影音對會員年增與 ARM 年增的侵蝕（每年各扣 0／0.5／1.5 個百分點）、AI 內容成本節省的留存比例（60%／35%／10%）分化；"
              "GenAI 可節省的內容成本比例（FY2027 1% 線性到 FY2032 10%）三情境相同。依據：公司稱 GenAI 已用於約 300 部作品、廣告層 2027 年再進 15 國、2026 年廣告指引下修；觀看時數 2025 年 +1.5%、2026 上半年 +2%（均為 Interested-party）。分化幅度為判斷，不是觀測值；權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格與樣板的偏離：(1) 公司自 2025 年起停止揭露會員數與 ARM，FY2025、FY2026 會員為 Assumed（mg25、mg26；合計對照公司「超過 325M」），ARM 由地區營收推得；(2) 廣告營收只有公司總數說法，地區分攤占比為 Assumed，只影響地區內拆分；"
              "(3) EBIT（DCF）＝GAAP 營業利益（股份薪酬計為費用）；FCFF 加回內容攤銷、扣內容現金支出（內容以現金計）；(4) 相對倍數的 PSG 成長比＝模型情境 B FY2027E 營收年增 ÷ 同業中位前瞻（曆年 2027）營收年增（規格「NTM 對 NTM」），不用 TTM，理由見 README.md 決策紀錄；資料庫 TTM 法與「同業改用 TTM」列在 Sens；"
              "(5) 收支關卡期間 FY2026–FY2030；股利為 0；(6) 租賃負債不另扣（營業租賃成本已在營業費用內）；表外內容承諾 25.2B 屬未來內容現金支出，已在 FCFF 內，不另扣；(7) 預測年以固定匯率（美元）推，不預測匯率。")
put(RD, "A15", "路線歸屬：Netflix 屬 AI 軟體地圖「內容、串流與 IP」次產業（AI 方向分歧）；模型檔放 software_ai/netflix。整合由主持者依 README.md「整合待辦」處理。")
put(RD, "A16", "已知限制：2025 年起各地區會員數與 ARM、各地區廣告營收、GenAI 節省金額、Q4 不動產交易金額、第二個 β 來源、FY2028 共識均未找到（見 research_netflix.md）；地區營收含匯率與避險損益，預測年不預測匯率。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家（Spotify 股數與營收頁面快照為 2026-11-20，價格為現價日）。逾期值仍列入，下次改版更新。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("Seg→Q→PL", "Q3'26 地區營收 x 上年同期季節性（h_q4）", "Q4'26E 與 FY2026E 地區營收", "最新季水準持平；不外推改善或惡化"),
       ("In→PL", "會員年增（mg25–mg32）、ARM 年增（ag）、情境侵蝕（erm、era）", "各地區會員、訂閱 ARM、訂閱營收", "會員↑或 ARM↑→訂閱營收↑；侵蝕↑→兩者↓"),
       ("In→PL", "廣告營收（ad25、ad26、情境成長 adg27／adg32）、地區占比", "廣告營收與地區分攤", "廣告↑→營收↑；分攤只改地區拆分"),
       ("In→PL", "基準內容強度（ci27、ci32）、GenAI 可節省比例（ais27、ais32）、留存比例（kp）", "內容攤銷、留存的 AI 節省", "節省 x 留存↑→攤銷↓→營業利益↑"),
       ("In→PL", "現金÷攤銷比率（g_ratio、rt27、rt32）", "內容現金支出", "比率↑→FCFF↓（攤銷不變）"),
       ("In→PL", "其他營收成本率、營業費用率路徑（opx32）", "營業利益", "營運槓桿"),
       ("PL→DCF", "EBIT、折舊、內容現金調整、資本支出、營運資金", "FCFF 與現值", "FCFF＝NOPAT＋折舊＋攤銷 − 內容現金支出 − 資本支出 − 營運資金增加"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（NFLX，{FN.PXFILE}，Yahoo Finance，單一來源）；美國 10 年期公債 {RF['value']:.2%}（{RF['date']}，software_ai/data/market_params_{FN.PX.DATE}.json，CBOE ^TNX）；同業 P/S {PXD}（peer_ps.d/{FN.PX.DATE}/netflix.csv）；β StockAnalysis 5 年 {sg('beta_ss')[1]}（{sg('beta_ss')[3]}）。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 美元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF({Vv("ev","C")}<0,"是","否")'), "；現價隱含企業價值為負：", e(f'IF(RevDCF!B{RVR["evr"]}<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'), "）；終值自洽檢查：", e(Vv("tvck")), "；永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"),
                  e(f'IF({Vv("tvsh","C")}>0.8,"（超過 80%，標示）","")'), "。FY2026 營收對共識 ", T0(f"Recon!E{RCR['rev26']}", "+0.0%;-0.0%"), "、Q4'26 營收對公司指引 ", T0(f"Recon!E{RCR['q4rev']}", "+0.0%;-0.0%"), "（10% 界線：",
                  e(f'IF(ABS(Recon!E{RCR["rev26"]})>0.1,"觸發","未觸發")'), "）。診斷：WACC ", T0(Vv("wacc"), "0.00%"), "（β ", T0(I("beta"), "0.00"), "），DCF 與 Comparable 差距主要來自相對倍數重估（觀察四）。"))
put(RD, "A31", "重判觸發點：(1) Q4'26（2027-01-21 公布）營收低於指引 13,442 或 2027 年營收指引年增低於 10%；(2) 2027 年廣告營收指引低於 35 億美元（模型情境 B 約 35 億）；(3) 公司揭露 GenAI 節省內容成本的金額或內容攤銷年增明顯低於營收年增；(4) 年度 What We Watched 報告（2027 年第一季）觀看時數轉負；(5) 再度出現大型併購（2026 年華納兄弟競購失利，過渡貸款承諾已終止）。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("AI 內容與短影音分走使用時間", "是（會員與 ARM 侵蝕 erm、era，三情境）", "觀看時數 2025 年 +1.5%、2026 上半年 +2%；YouTube、TikTok 競爭", "觀看時數、地區營收 F/X 中性年增"),
         ("廣告層放大不如預期", "是（廣告成長三情境）", "2026 年廣告指引由約 30 億下修到約 27 億", "廣告營收指引、廣告層國家數"),
         ("AI 節省被競爭吃掉", "是（留存比例 kp 三情境）", "同業同樣取得 GenAI 工具；人才與授權價格", "內容攤銷年增 vs 營收年增"),
         ("內容支出再加速", "是（現金÷攤銷比率 rt27、rt32）", "直播運動與授權擴大（直播約占 2026 年內容支出 5%）", "內容現金支出 ÷ 攤銷"),
         ("大型併購", "否（不預測）", "2026-02 華納兄弟合併協議終止、獲終止費 28 億；公司稱會做選擇性併購", "8-K Item 1.01"),
         ("匯率", "否（固定匯率）", "地區營收含匯率與避險損益；EMEA、LATAM 波動", "F/X 中性營收年增")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Seg／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{VDATE}_Netflix個股模型_v{VER}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，PS 與 PSG，方法 v2）：資料庫 geo_base ", T0(Vv("rm_geo"), "0.000"), "（PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "、PSG 讀數 ", T0(Vv("rm_psg"), "0.000"),
                  "，兩讀數差 ", T0(Vv("rm_div"), "0%"), e(f'IF({Vv("rm_div")}>0.3,"，大於 30%","，未超過 30%")'),
                  f"）。TTM 成長比 {_GR['value']:.3f}＝本公司 TTM 營收年增 {_GR['company_g']:.1%} ÷ 同業中位 {_GR['peer_median_g']:.1%}（{_GR['quarter']} 季同業 {_GR['n_peers']} 家）。本版 PSG 成長比依規格「本公司 NTM ÷ 同業 NTM」，兩邊同為曆年 2027：模型情境 B FY2027E 營收年增 ÷ 同業中位前瞻年增（StockAnalysis 共識，非曆年者按重疊月數加權）＝", T0(Vv("rm_fg"), "0.000"),
                  "，前瞻 PSG 讀數 ", T0(Vv("rm_fpsg"), "0.000"), "，相對倍數＝√（PS 讀數 x 前瞻 PSG 讀數）＝", T0(Vv("rel"), "0.000"), "。同業名單在看結果前定好：串流與影視（Disney）、訂閱制媒體（Spotify）、注意力與影音廣告（Alphabet／YouTube、Meta）、娛樂 IP（Take-Two）；WBD、Paramount Skydance、Roku、Comcast 不在本批收盤檔（缺）。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 美元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 美元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 美元；股份薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived；低於 15%，G13 延伸期收斂不適用），主模型已計為費用，加回讀數只作對照。"))
put(RD, "A43", FX("股數（DCF 規格第 3a 節）：基準＝2026-09-30 流通股 ", T0(I("sh_out"), "#,##0.0"), " 百萬＋選擇權 ", T0(I("opt_n"), "#,##0.0"), " 百萬（加權履約價 ", T0(I("opt_k"), "0.00"), " 美元）以現價做庫藏股法＋RSU ", T0(I("rsu_n"), "0.00"), "＝",
                  T0(I("sh_val"), "#,##0.0"), " 百萬股（Derived）；Sens 低案＝流通股、高案＝全部選擇權與 RSU。現金、債務與股數同為 2026-09-30。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑）乘相對倍數乘目標日 TTM 營收，除以基本流通股數（不加淨現金、Netflix 無非控制權益）。股數口徑：所有 P/S 倍數（本公司現行、同業、歷史相對倍數庫）一律用基本流通股（市值＝價格 x 流通股），Comparable 每股價值同樣除以基本流通股（v0.2 起；把現價的倍數代回去才會得到現價），DCF 每股價值除以稀釋股數（庫藏股法）；WACC 權重與反向 DCF 的現價股權價值亦用稀釋股數。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。Spotify 報表歐元，資料商換美元；歷史序列的 TTM 營收年增以季末匯率換回歐元報表幣別計（relmult_hist.py 換匯表 2026-12-21 加 SPOT；README 決策紀錄第 14 項）。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：現金流為美元，讀 software_ai/data/market_params_" + FN.PX.DATE + ".json 的 US＝" + f"{RF['value']:.2%}（{RF['date']}，{RF['tag']}）；ERP 5%，β＝StockAnalysis 5 年 {sg('beta_ss')[1]} 的 Blume 調整（區間 ∓0.30）。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：Netflix 的 AI 需求端證據（均為公司說法，Interested-party）：GenAI 用於約 300 部作品（以後期製作為主）、收購 InterPositive（GenAI 製片工具）、以 LLM 改善片名推薦與搜尋、廣告全流程 AI 工具。Netflix 不自建 AI 算力，推論與生成向雲端與工具商購買。")
put(RD, "A48", "未找到／未查（缺哪個數字）：2025 年起各地區會員數與 ARM；各地區廣告營收；GenAI 節省的內容成本金額；Q4 不動產交易金額與性質；第二個 β 來源；FY2028 共識；第二個股價來源。")
put(RD, "A49", "量測到的事實（Verified，逐列見 Q、Seg、Hist 頁與 facts_netflix.csv）：季度與年度 US GAAP 科目、內容攤銷與內容資產增加、地區營收（11 季）、2023–2024 年底各地區會員與 Q4'24 ARM、資產負債表、股數與選擇權；Interested-party：2025 年底會員「超過 325M」、廣告營收、公司指引、GenAI 說法、共識與媒體轉述；"
              "Derived：其他營收成本、營業費用、內容現金支出、比率參數、ARM、β（Blume）、相對倍數；Assumed（區間見 In 頁）：會員年增、ARM 年增、侵蝕、廣告成長與地區占比、內容強度、AI 節省與留存、現金÷攤銷比率、營業費用率、稅率、ERP、永續成長率、情境權重。")
put(RD, "A50", "DCF 標準規格 v1.1.4 套用：(1) NOPAT＝EBIT − MAX(0, EBIT) x 稅率；(2) Val 頁『終值假設是否自洽』檢查列；(3) 第 3a 節：現金與短期投資計入、有息債務取本金口徑、選擇權庫藏股法；Netflix 無非營業權益投資與非控制權益。")
if DIR_UNDET:
    put(RD, "A51", DIR_BANNER)
_SC = list((SENS or {}).get("cases", {}).items())
_NG = [(k, v) for k, v in _SC if isinstance(v.get("gate"), (int, float)) and v["gate"] < 0]
put(RD, "A52", FX("失效條件（可觀察）：收支關卡（FY2026–FY2030 FCFF − 稅後利息 − 股利，情境 B ", T0(Vv("gate_B"), "#,##0"), " 百萬美元）", e(Vv("gate_chk")), "；敏感度 ", str(len(_SC)), " 案中收支關卡不通過 ", str(len(_NG)), " 案。",
                  "估值評等（", e(Vv("val_rating")), "）的推翻條件見重判觸發點與 Recon 頁反解。"))
put(RD, "A53", FX("待判斷（交專案負責人）：(0) 評等由相對倍數決定：採用值 ", T0(Vv("rel"), "0.00"), " 倍回到歷史中位附近，現行只有約 ", T0(Vv("own_ratio"), "0.00"), " 倍；停在現行水準或只用 1.00 倍時的目標價見 Sens；(1) 相對倍數 PSG 成長比用前瞻對前瞻（本版）或 TTM 對 TTM（資料庫讀法，Sens 列）；(2) 同業名單是否加入 WBD、Paramount Skydance、Roku、Comcast（需補收盤檔）。（原第 3 項 Spotify 歷史序列換匯表：2026-12-21 已加入，見 README 決策紀錄第 14 項。）"))
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_netflix.py → data/facts_netflix.csv、data/research_netflix.md"),
                              ("官方資料", "Netflix 股東信（SEC EDGAR 8-K 附件 99.1，Q4'24–Q3'26）、10-Q（Q3'26）、10-K（FY2025）、8-K（2026-02-27 Item 1.02）；URL 見 facts_netflix.csv 出處欄"),
                              ("現價", f"software_ai/data/px/closes_{FN.PX.DATE}.csv（NFLX 與同業 DIS、SPOT、GOOGL、META、TTWO；每週換價）"),
                              ("利率與 β", f"software_ai/data/market_params_{FN.PX.DATE}.json（US）、StockAnalysis 統計頁"), ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw、peer_ps.d/{FN.PX.DATE}/netflix.csv、out/netflix.json）"),
                              ("市場反應", "BNN Bloomberg 2026-07-17、bdnews24（路透轉載）2026-10-21；StockAnalysis 預估頁 2026-12-11")]):
    put(SO, f"A{3+i_}", a); put(SO, f"B{3+i_}", b_)

ROWMAP = {"IN": INR, "PR": PR, "IX": IX, "RID": RID, "VR": VR, "RVR": RVR, "RCR": RCR, "DR": DR, "CFR": CFR, "SE_ROWS": SE_ROWS, "SE_BASE": SE_BASE, "SE_STALE": SE_STALE, "SE_STATUS": SE_STATUS, "SE_BID": SE_BID,
          "SE_END": SE_END, "SE_TORN": SE_TORN, "STDH": STDH, "STD_NOTE": STD_NOTE, "PLSUM": PLSUM, "HR": HRW, "SCN_ROWS": SCN_ROWS, "SE_FP": SE_FP, "BUILD_ID": BUILD_ID, "QROW": QROW, "SGR": SGR,
          "SEGCHK": SEGCHK, "SEG_EB_CHK": SEG_EB_CHK, "HCHK1": HCHK1, "HCHK2": HCHK2, "HR_": HR_,
          "SENS_DEF": [[k, s_, ov, lab] for k, s_, ov, lab, st in SENS_DEF], "IN_LAST": IN_LAST, "IN_ROWS": [[x[0], x[1], x[3], (None if isinstance(x[4], str) else x[4]), x[5]] for x in IN_ROWS if x[0] != "#"],
          "SB": SB}
if os.environ.get("ROWMAP"):
    json.dump(ROWMAP, open(os.environ["ROWMAP"], "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
wb.save(OUT)
print("saved", OUT, BUILD_ID)
