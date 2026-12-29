#!/usr/bin/env python3
"""Shopify（NASDAQ／TSX：SHOP）個股模型 v0.1：命題（代理式購物〔AI 代買〕讓商家需要能被代理讀取與結帳的店面與支付，Shopify 受益；
風險是代理把購物入口集中到模型商手上、壓縮平台抽成）＋營收分部（訂閱解決方案＝MRR 推導；商家解決方案＝GMV × 抽成率，含 Shopify Payments）
→ 損益 → DCF／P/S 主腿 → 目標價（美元，每股）。

用法：
  python3 software_ai/shopify/build_shopify.py <raw.xlsx> [--sens sens.json] [--set key=value ...]
  （--set 只改 In 頁基準欄 E，供 sens_shopify.py 逐案整本重算用）
本版未預設投資觀點。金額＝百萬美元（US GAAP），會計年度＝曆年。
歷史數字取自 facts_shopify.py（同一份資料寫出 data/facts_shopify.csv）；寫死的輸入由 data/inputs/in.csv 擁有。樣板：software_ai/netflix/（版面、檢查與流程，曆年美股口徑；源自美團／阿里巴巴樣板）；
抽成結構（GMV × 抽成率）參照 software_ai/meituan/。Tokenomics：不適用（Shopify 的 AI 命題作用在 GMV 與抽成率，不是算力單位成本；見 README）。
"""
import datetime, hashlib, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import facts_shopify as FN  # noqa: E402

VER = "0.3"
PXDATE = FN.PXDATE
PXD = PXDATE.isoformat()
VALDATE = datetime.date(2026, 9, 30)
DATADATE = datetime.date(2026, 12, 24)
BUILDDATE = datetime.date(2026, 12, 29)
FYE26 = datetime.date(2026, 12, 31)
VDATE = os.environ.get("VDATE", "20261229")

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
CSR9 = qsum("csub", 5, 8) / qsum("rsub", 5, 8)
CMR9 = qsum("cmer", 5, 8) / qsum("rmer", 5, 8)
LOANK = QD["loans"][7] / qsum("gmv", 4, 8)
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


QKEYS_ORDER = ["rev", "rsub", "rmer", "cor", "csub", "cmer", "gp", "sm", "td", "ga", "tl", "opx", "oi", "intinc", "nonop", "pbt", "tax", "ni",
               "da", "sbc", "ocf", "capex", "fcf", "buyb", "gmv", "mrr", "loans"]
QROW = {k: 4 + i for i, k in enumerate(QKEYS_ORDER)}
Qr = QROW
BAL = {"mrr", "loans"}

sec("A. 日期、現價、股數與資產負債（DCF 規格 v1.1.4 第 3a 節取數規則）")
inp("data_date", "資料截止日（最新財報＝Q3 2026，2026-11-03 發布；Q4 2026 預計 2027-02 公布）", "日期", None, DATADATE, None, "Derived", "最新季度實績 Q3 2026；2026-12-21 前無新季度實績（G14 第 5 點）")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", f"{FN.PXFILE} 價格日（Yahoo Finance 日線收盤）")
inp("val_date", "評價日（資產負債表日；DCF 價值日）", "日期", None, VALDATE, None, "Derived", "Q3 2026 資產負債表日")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(@px_date@,12)", None, "Derived", "原則第 10 節第 26 條")
inp("fye26", "FY2026 會計年度結束日", "日期", None, FYE26, None, "Verified", "會計年度＝曆年")
inp("px", f"現價（SHOP，NASDAQ，{PXD} 收盤，美元／股）", "美元", None, sg("px")[1], None, "Verified", sg("px")[5], "Yahoo Finance 日線收盤（未還原股利）；單一來源；Shopify 不發股利", "0.00")
inp("sh_a", "Class A 次級表決權股（2026-09-30）", "百萬股", None, sg("sh_a")[1], None, "Verified", sg("sh_a")[5], "評價日之後的買回不計（現金與股數同一日）", "#,##0.000")
inp("sh_b", "Class B 限制表決權股（2026-09-30）", "百萬股", None, sg("sh_b")[1], None, "Verified", sg("sh_b")[5], "另有 1 股 Founder Share（無經濟權益，不計）", "#,##0.000")
inp("sh_out", "流通股數（Class A＋Class B，2026-09-30）", "百萬股", None, "=@sh_a@+@sh_b@", None, "Derived", "上列兩項相加", "", "#,##0.0")
inp("opt_n", "流通在外選擇權（2026-09-30）", "百萬股", None, sg("opt_n")[1], None, "Verified", sg("opt_n")[5], "庫藏股法", "#,##0.000")
inp("opt_k", "選擇權加權平均履約價", "美元", None, sg("opt_k")[1], None, "Verified", sg("opt_k")[5], "", "0.00")
inp("rsu_n", "流通在外限制型股票單位", "百萬股", None, sg("rsu_n")[1], None, "Verified", sg("rsu_n")[5], "", "#,##0.000")
_sh0 = sg("sh_a")[1] + sg("sh_b")[1]
inp("sh_ps", "同業比較用股數（基本流通股）", "百萬股", None, "=@sh_out@", None, "Derived", "同業 P/S 與歷史相對倍數的市值都用基本流通股，反推本公司每股也要除以同一種股數（2026-12-24 改；原本除以稀釋股數，低估約 0.7%）", "", "#,##0.0")
inp("sh_val", "評價日股數（流通股＋選擇權庫藏股法增量＋RSU；低＝流通股、高＝流通股＋全部選擇權＋RSU）", "百萬股", _sh0, "=@sh_out@+@opt_n@*MAX(0,1-@opt_k@/@px@)+@rsu_n@",
    _sh0 + sg("opt_n")[1] + sg("rsu_n")[1], "Derived", "DCF 規格 v1.1.4 第 3a 節：取最接近完全攤薄的股數；選擇權以加權平均履約價、現價做庫藏股法",
    "Q3 2026 稀釋加權股數 1,290.7（季內平均，含買回前股數，不用）", "#,##0.0")
inp("cash_c", "現金及約當現金（2026-09-30）", "百萬美元", None, sg("cash")[1], None, "Verified", sg("cash")[5], "", "#,##0.0")
inp("ms", "有價證券（流動，2026-09-30）", "百萬美元", None, sg("ms")[1], None, "Verified", sg("ms")[5], "", "#,##0.0")
inp("lti", "長期投資（長期有價證券，2026-09-30）", "百萬美元", None, sg("lti")[1], None, "Verified", sg("lti")[5], "", "#,##0.0")
inp("eqinv", "股權及其他投資（2026-09-30；以公允價值列帳 3,205＋其他 1,706）", "百萬美元", None, sg("eqinv")[1], None, "Verified", sg("eqinv")[5], "以公允價值列帳 3,205（Affirm、Global-E、Klaviyo 等）；其他 1,706 為無易於決定公允價值者（衡量替代法，主要為私募）；股權橋按下列計入比例加入", "#,##0.0")
inp("eqm", "權益法投資（Flexport，2026-09-30）", "百萬美元", None, sg("eqm")[1], None, "Verified", sg("eqm")[5], "", "#,##0.0")
inp("inv_k", "股權投資計入比例（股權及其他投資＋權益法投資進股權橋的比例）", "%", 0.5, 1.0, 1.0, "Assumed", "上市股權可隨時出售，但處分時須繳資本利得稅、私募股權流動性低；基準按帳面全額，低案打五折", "只影響股權橋", "0%")
inp("debt0", "有息債務（2026-09-30）", "百萬美元", None, sg("debt")[1], None, "Verified", sg("debt")[5], "租賃負債不另扣（營業租賃成本已在營業費用內）", "#,##0.0")

sec("B. 營收：訂閱解決方案（MRR × 12 × 換算係數）＋商家解決方案（GMV × 抽成率；FY2026E 第四季由 Q3 2026 x 上年季節性推得）")
inp("h_q4", "Q4 2026 GMV、MRR 與分部營收相對『Q3 2026 x (Q4 2025 ÷ Q3 2025)』的調整", "%", -0.03, 0.0, 0.03, "Assumed", "規則：第四季＝最新季 x 上年同期季節性（不外推改善或惡化）；公司 Q4 營收指引年增「低三十幾 %」（Interested-party，Recon 頁對照）", "", "0.0%")
inp("g_gmv27", "基準 GMV 年增 FY2027（代理式購物增量之前）", "%", 0.17, 0.22, 0.27, "Assumed", "GMV 年增 FY2024 23.9%、FY2025 29.5%、9M 2026 29.6%、Q3 2026 29.5%（Hist、Q 頁 Derived）；共識 FY2027 營收 +26.4%（Interested-party）", "大數法則下減速；FY2027 起依情境加代理式購物增量", "0.0%")
inp("g_gmv32", "基準 GMV 年增 FY2032（FY2027 起線性）", "%", 0.08, 0.12, 0.15, "Assumed", "無直接證據；全球電商年增約一成、Shopify 持續拿市占（國際、線下、B2B、大型品牌）", "", "0.0%")
inp("att27", "抽成率 FY2027（商家解決方案營收 ÷ GMV；代理效果前）", "%", 0.0240, 0.0248, 0.0255, "Assumed", "FY2023 2.21%、FY2024 2.23%、FY2025 2.33%、9M 2026 2.42%（Hist、Q 頁 Derived）；上升主因 Shopify Payments 滲透率 Q3 2025 65% → Q3 2026 68%（Verified）", "抽成率＝支付滲透率 x 支付費率＋其他商家服務（Capital、Installments、Balance、運送、應用分潤）；後兩者未拆揭露", "0.00%")
inp("att32", "抽成率 FY2032（FY2027 起線性；代理效果前）", "%", 0.0240, 0.0265, 0.0285, "Assumed", "滲透率上限約 75%–80%（無揭露上限；Assumed）；國際與線下支付擴張；費率競爭（PayPal、Stripe、Adyen）", "", "0.00%")
inp("mg27", "MRR 年增 FY2027", "%", 0.10, 0.15, 0.20, "Assumed", "MRR 年增 FY2024 23.6%、FY2025 15.2%、Q3 2026 19.2%（Q 頁 Derived；Plus 方案占比上升）", "", "0.0%")
inp("mg32", "MRR 年增 FY2032（FY2027 起線性）", "%", 0.05, 0.08, 0.12, "Assumed", "無直接證據；商家數成長放緩、方案升級與調價", "", "0.0%")
inp("ag26", "代理式購物（AI 代理推薦與代買）占 GMV 比例 FY2026E", "%", 0.005, 0.01, 0.02, "Assumed", "公司稱 AI 搜尋帶來的訂單 Q3 2026 年增 3.3 倍、基期小，未揭露金額與占比（Interested-party；未找到）", "只作代理式購物增量的起點；FY2026E 實績已含", "0.0%")
inp("agp_A", "情境 A：代理式購物占 GMV 比例 FY2032（由 FY2026E 線性）", "%", None, 0.10, None, "Assumed", "代理入口逐步普及；Google AI Mode／Gemini 原生結帳 2026-09 起對 Shopify 商家開啟、Copilot 結帳 2026-01（Interested-party，媒體整理）", "", "0%")
inp("agp_B", "情境 B：同上", "%", None, 0.10, None, "Assumed", "同上；基準＝FY2032 一成 GMV 經代理成交", "", "0%")
inp("agp_C", "情境 C：同上", "%", None, 0.20, None, "Assumed", "同上；C＝代理成為主要購物入口（集中到模型商）", "", "0%")
inp("agu_A", "情境 A：代理式 GMV 中屬新增需求的比例（其餘為既有通路移轉）", "%", None, 0.50, None, "Assumed", "AI 推薦帶來的新買家訂單率為其他線上通路的兩倍、轉換率高 64%（Interested-party）；74% 的 AI 成交在前百大品類以外（長尾商家受益）", "受益端：代理把長尾商家帶給新買家", "0%")
inp("agu_B", "情境 B：同上", "%", None, 0.25, None, "Assumed", "同上；基準＝四分之一為新增", "", "0%")
inp("agu_C", "情境 C：同上", "%", None, 0.10, None, "Assumed", "同上；C＝代理主要是把既有購物搬到模型商介面", "", "0%")
inp("agc_A", "情境 A：代理式 GMV 上 Shopify 抽成的流失比例（結帳改走代理方支付、分潤給模型商）", "%", None, 0.05, None, "Assumed", "財務長：代理通路的商家經濟條件與一般通路「完全相同」、未揭露分潤（Interested-party）；Shop Pay 可在 Claude、Grok 等代理內結帳", "侵蝕端：代理把入口集中到模型商，壓縮平台抽成", "0%")
inp("agc_B", "情境 B：同上", "%", None, 0.20, None, "Assumed", "同上；基準＝部分代理改用自有或第三方支付（OpenAI 的 Instant Checkout 曾向商家收費，2026-03 終止；媒體整理）", "", "0%")
inp("agc_C", "情境 C：同上", "%", None, 0.40, None, "Assumed", "同上；C＝模型商掌握結帳與支付，Shopify 只剩店面與商品資料", "", "0%")

sec("C. 成本：分部營收成本率、營業費用（含交易與放款損失）、Shopify Capital 放款")
inp("cs27", "訂閱解決方案營收成本率 FY2027", "%", 0.19, 0.21, 0.23, "Assumed", f"FY2024 18.5%、FY2025 18.9%、9M 2026 {CSR9:.1%}（Hist、Q 頁 Derived）；雲端託管與內嵌 AI 推論（Sidekick 單次對話成本 Q2→Q3 降 28%，Interested-party）", "", "0.0%")
inp("cs32", "訂閱解決方案營收成本率 FY2032（FY2027 起線性）", "%", 0.17, 0.21, 0.25, "Assumed", "無直接證據；AI 推論成本下降與使用量上升互抵", "", "0.0%")
inp("cm27", "商家解決方案營收成本率 FY2027", "%", 0.60, 0.615, 0.63, "Assumed", f"FY2024 60.9%、FY2025 62.3%、9M 2026 {CMR9:.1%}（Hist、Q 頁 Derived）；主要為支付處理與發卡、網路費", "", "0.0%")
inp("cm32", "商家解決方案營收成本率 FY2032（FY2027 起線性）", "%", 0.58, 0.61, 0.64, "Assumed", "無直接證據；大型商家費率較低（成本率上升）與規模效益互抵", "", "0.0%")
inp("opx_q4", "Q4 2026 營業費用（含交易與放款損失）占營收", "%", 0.29, sg("g_q4opx")[1], 0.30, "Interested-party", sg("g_q4opx")[5] + "：" + sg("g_q4opx")[4], "公司指引；Q4 2025 實際 28.9%", "0.0%")
inp("opx32", "營業費用（含交易與放款損失）占營收 FY2032（由 FY2026E 線性）", "%", 0.24, 0.27, 0.31, "Assumed", "FY2024 38.3%、FY2025 35.4%、9M 2026 34.3%（Hist、Q 頁 Derived；研發占比最高）；Q4 季節性較低", "銷售及行銷＋研究及開發＋一般及行政＋交易與放款損失", "0.0%")
inp("sbc_pct", "股份基礎薪酬占營收（近四季；DCF 計為費用）", "%", None, f"=Q!N{Qr['sbc']}/Q!N{Qr['rev']}", None, "Derived", "Q 頁近四季", "營業利益已含（GAAP）；低於 15%，G13 延伸期收斂不適用；Recon 頁另列加回讀數", "0.00%")
inp("sbc_q4", "Q4 2026 股份薪酬（公司指引 155）", "百萬美元", None, sg("g_q4sbc")[1], None, "Interested-party", sg("g_q4sbc")[5], "只進 Q4 2026 現金流", "#,##0")
inp("da_pct", "折舊與攤銷占營收（Q1 2026–Q3 2026）", "%", None, f"=Q!M{Qr['da']}/Q!M{Qr['rev']}", None, "Derived", "Q 頁前三季", "持平", "0.00%")
inp("cx_pct", "資本支出占營收", "%", 0.001, 0.002, 0.005, "Assumed", "FY2024 0.2%、FY2025 0.2%、9M 2026 0.1%（Hist、Q 頁）；輕資產（雲端代管）", "", "0.0%")
inp("loan_k", "放款與商家預支款餘額占年度 GMV（Shopify Capital）", "%", 0.004, LOANK, 0.006, "Derived", "2026-09-30 餘額 2,350 ÷ 近四季 GMV（Q 頁；FY2024 0.42%、FY2025 0.47%）", "餘額增量進 FCFF（放款為營運所需資本；公司自 2026-04 起把商家預支款列投資活動、自由現金流不含）", "0.000%")
inp("loan_in", "Shopify Capital 放款增量是否扣入 FCFF（1＝扣；0＝不扣，同公司自由現金流定義）", "0／1", 0, 1, None, "Assumed", "放款收益在商家解決方案營收內、損失在交易與放款損失內，故放款增量屬營運投資", "", "0")

sec("E. 損益與現金流（比率參數基準＝持平於最近實績；G2 第 3 條）")
inp("y_cash", "現金與有價證券收益率（EPS 用）", "%", 0.03, 0.04, 0.05, "Assumed", "利息收入 Q3 2026 65 x 4 ÷ 現金與有價證券約 5,250＝約 5.0%；含 Flexport 可轉債利息；美國短期利率約 4%", "只進 EPS，不進 FCFF；不預測股權投資公允價值損益", "0.0%")
inp("fin_net", "營業外淨額（年；現金與有價證券收益；不預測股權投資損益與匯兌）", "百萬美元", None, "=@y_cash@*(@cash_c@+@ms@+@lti@)", None, "Derived", "上列", "只進損益與 EPS，不進 FCFF", "#,##0")
inp("tax", "稅率", "%", 0.15, 0.21, 0.265, "Assumed", "有效稅率受股權投資損益與遞延所得稅備抵迴轉扭曲（FY2025 18.4%、9M 2026 15.6%；Hist、Q 頁）；加拿大法定約 26.5%、美國 21%", "", "0.0%")
inp("wc_k", "營運資金增加占營收增量（不含放款）", "%", -0.03, 0.0, 0.03, "Assumed", "訂閱預收與應付商家款互抵；近年營運資金變動互有正負（Q 頁）", "", "0%")
inp("dps0", "每股股利（Shopify 不發股利）", "美元", None, 0, None, "Verified", FN.SRC["10K25"] + "（10-K：未曾宣告現金股利）", "收支關卡的股利項為 0", "0.00")

sec("F. 折現率與估值規則")
inp("rf", f"無風險利率（美國 10 年期公債，{RF['date']}）", "%", None, sg("rf")[1], None, RF["tag"], sg("rf")[5], "全批統一市場輸入（G14）", "0.00%")
inp("rf_date", "無風險利率基準日", "日期", None, datetime.date.fromisoformat(RF["date"]), None, RF["tag"], sg("rf")[5], "寫入 In 頁（G4 第 3 條）")
inp("beta_ss", "β 原始值（StockAnalysis 5 年）", "倍", None, sg("beta_ss")[1], None, "Verified", sg("beta_ss")[5] + "（" + sg("beta_ss")[3] + "）", "", "0.00")
inp("beta_yh", "β 原始值（Yahoo Finance 5 年月報酬）", "倍", None, sg("beta_yh")[1], None, "Verified", sg("beta_yh")[5] + "（頁面快照 " + sg("beta_yh")[3] + "）", "", "0.00")
inp("beta", "β（兩來源各自 Blume 調整後平均＝0.67 x 原始＋0.33；低／高＝∓0.30）", "倍", 1.806, "=AVERAGE(0.67*@beta_ss@+0.33,0.67*@beta_yh@+0.33)", 2.406, "Derived", "上列兩來源；區間對齊 docs/plan/自算產業β_20261105.md 的 ∓0.3 規則", "", "0.00")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格預設 5%", "", "0.0%")
inp("kd_sp", "負債成本相對無風險利率的利差（無債務，只用於 WACC 公式）", "%", None, 0.01, None, "Assumed", "Shopify 無有息債務；本列不影響數值", "", "0.0%")
inp("g_tv", "永續成長率（美元名目）", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 規格第 3 節預設 3%（2–4%）", "", "0.0%")
inp("rm_ps", "相對倍數 PS 讀數（歷史相對 PS 中位）", "倍", None, RMG["ps_reading"], None, "Derived", "software_ai/data/relmult_hist/out/shopify.json：ps_reading（窗口 20 季，同業 5 家）", "", "0.000")
inp("rm_psgh", "相對倍數 PSG 歷史中位（未乘成長比）", "倍", None, RMG["psg_stats"]["median"], None, "Derived", "同上：psg_stats.median", "", "0.000")
for k_, lab_ in (("pfg_shop", "Shopify FY2027E"), ("pfg_amzn", "Amazon FY2027E"), ("pfg_meli", "MercadoLibre FY2027E"), ("pfg_se", "Sea FY2027E"), ("pfg_pypl", "PayPal FY2027E"), ("pfg_xyz", "Block FY2027E")):
    inp(k_, f"前瞻營收年增（共識）：{lab_}（曆年）", "%", None, sg(k_)[1], None, "Interested-party", sg(k_)[5] + "：" + sg(k_)[4], "賣方預估；只留紀錄（前瞻 PSG 讀數，不作敏感度）", "0.0%")
inp("rm_pgf", "同業中位前瞻營收年增（FY2027E；五家皆曆年制）", "%", None, "=MEDIAN(@pfg_amzn@,@pfg_meli@,@pfg_se@,@pfg_pypl@,@pfg_xyz@)", None, "Derived", "上列 StockAnalysis forecast 頁共識（2026-12-21 擷取）", "只留紀錄（前瞻 PSG 讀數，不作敏感度）（分子同為共識）", "0.0%")
_fwd = (RMG["ps_reading"] * RMG["psg_stats"]["median"] * sg("pfg_shop")[1] / sorted([sg(k)[1] for k in ("pfg_amzn", "pfg_meli", "pfg_se", "pfg_pypl", "pfg_xyz")])[2]) ** 0.5
REL_LO, REL_HI = RMG["ps_stats"]["min"], RMG["ps_stats"]["max"]          # 自身近 20 季相對 P/S 的最低、最高
REL_CAP = min(max(RMG["geo_base"], REL_LO), REL_HI)                       # 相對倍數不得超出自身近 20 季範圍（2026-12-24）
REL_CLIPPED = abs(REL_CAP - RMG["geo_base"]) > 1e-9
inp("rel_adj", "同業倍數相對調整：相對倍數（relmult_hist 同口徑讀數：歷史 PS 讀數與 PSG 讀數〔TTM 成長比〕幾何平均）", "倍", (None if REL_CAP <= REL_LO + 1e-9 else max(RMG["sens"]["low"], REL_LO)), REL_CAP, min(RMG["sens"]["high"], REL_HI), "Derived",
    "software_ai/data/relmult_hist/out/shopify.json：geo_base；規格 docs/plan/歷史相對倍數_PS與PSG.md；PSG 成長比兩邊皆用 TTM 營收年增（同口徑）", f"基準與低／高都限制在自身近 20 季相對 P/S 的最低與最高之間；歷史 PSG 是用過去四季成長算的，乘前瞻成長比會變成一邊過去、一邊前瞻，v0.2 起不作敏感度", "0.000")
_dbm = PSP["db_last_quarter"]["median"]
_pb = PSP["peer_median_ps"]
inp("ps_med_in", f"同業 P/S＝{PXD} 現價中位（高案：資料庫最近一季中位）", "倍", None, _pb, _dbm, "Derived", PSP["source"] + "；Val 同業表 P/S 欄之中位數", f"G7：主腿同業中位 P/S 取 {PXD} 現價口徑；高案改取資料庫最近一季中位 {_dbm:.2f}（季末日 {PSP['db_last_quarter']['q']}）", "0.00")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（原則第 56 條）；預設、可撤回", "三情境企業價值皆為正時不影響數值", "0")
inp("w_dcf", "加權目標價：DCF 權重", "%", 0.3, 0.5, 0.7, "Assumed", "預設 DCF 50%＋Comparable 50%（個股模型原則第 4 節）", "", "0%")
inp("tpw_A", "情境權重 A（樂觀）", "%", None, 0.25, None, "Assumed", "DCF 標準規格第 3 節預設 25／50／25", "", "0%")
inp("tpw_B", "情境權重 B（基準）", "%", None, 0.50, None, "Assumed", "同上", "", "0%")
inp("tpw_C", "情境權重 C（保守）", "%", None, 0.25, None, "Assumed", "同上", "", "0%")
inp("g_q4rev", "公司指引：Q4 2026 營收年增（「低三十幾 %」，取 32% 讀數）", "%", None, sg("g_q4rev")[1], None, "Interested-party", sg("g_q4rev")[5], "只作對照，不進模型", "0%")
inp("g_q4fcfm", "公司指引：Q4 2026 自由現金流利益率（與 Q4 2025 相當）", "%", None, sg("g_q4fcfm")[1], None, "Interested-party", sg("g_q4fcfm")[5], "只作對照，不進模型", "0.0%")
inp("cons_tp", "市場共識目標價", "美元", None, sg("cons_tp")[1], None, "Interested-party", sg("cons_tp")[5] + "：" + sg("cons_tp")[4], "來源誘因：賣方預估；只作對照，不進模型", "0.00")
inp("cons_rev26", "市場共識 FY2026 營收", "百萬美元", None, sg("cons_rev26")[1], None, "Interested-party", sg("cons_rev26")[5], "只作對照", "#,##0")
inp("cons_rev27", "市場共識 FY2027 營收", "百萬美元", None, sg("cons_rev27")[1], None, "Interested-party", sg("cons_rev27")[5], "只作對照", "#,##0")
inp("cons_eps27", "市場共識 FY2027 EPS（非 GAAP）", "美元", None, sg("cons_eps27")[1], None, "Interested-party", sg("cons_eps27")[5], "非 GAAP，口徑與模型（GAAP）不同；只作對照", "0.00")

NAMES_SCN = {"agp_A", "agp_B", "agp_C", "agu_A", "agu_B", "agu_C", "agc_A", "agc_B", "agc_C", "tpw_A", "tpw_B", "tpw_C"}
SENS_SKIP = set()
SENS_NOMODEL = {"cons_tp", "cons_rev26", "cons_rev27", "cons_eps27", "g_q4rev", "g_q4fcfm", "rm_ps", "rm_psgh", "beta_ss", "beta_yh", "kd_sp",
                "pfg_shop", "pfg_amzn", "pfg_meli", "pfg_se", "pfg_pypl", "pfg_xyz", "rm_pgf"}

put(IN, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁，不進目標價）。標記＝Verified／Interested-party／Analogy／Assumed／Derived。本版未預設投資觀點。", BOLD)
put(IN, "A2", "事實來源：facts_shopify.py（寫出 data/facts_shopify.csv）、data/research_shopify.md；輸入值由 data/inputs/in.csv 擁有。金額百萬美元（US GAAP），會計年度＝曆年。Tokenomics：不適用（見 README）。", None)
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
for k, lab, unit, kA, kB, kC, fm in (("scn_agp", "代理式購物占 GMV 比例 FY2032", "%", "agp_A", "agp_B", "agp_C", "0%"),
                                      ("scn_agu", "代理式 GMV 中屬新增需求的比例", "%", "agu_A", "agu_B", "agu_C", "0%"),
                                      ("scn_agc", "代理式 GMV 上 Shopify 抽成的流失比例", "%", "agc_A", "agc_B", "agc_C", "0%"),
                                      ("scn_w", "情境權重", "%", "tpw_A", "tpw_B", "tpw_C", "0%")):
    SCN_ROWS[k] = r
    put(IN, f"A{r}", k); put(IN, f"B{r}", lab); put(IN, f"C{r}", unit)
    for col, kk in zip("DEF", (kA, kB, kC)):
        put(IN, f"{col}{r}", f"=E{INR[kk]}", None, None, fm)
    put(IN, f"G{r}", "Derived")
    put(IN, f"H{r}", f"引用 In 頁 {kA}／{kB}／{kC}；三情境只在代理式購物的占比、新增需求比例與抽成流失比例分化（見 README『情境分化依據』）")
    r += 1
IN.column_dimensions["A"].width = 14; IN.column_dimensions["B"].width = 60; IN.column_dimensions["H"].width = 60; IN.column_dimensions["I"].width = 50


def I(key):
    return f"In!$E${INR[key]}"


# =====================================================================================
# Q 頁：合併季度
# =====================================================================================
Q = S["Q"]
put(Q, "A1", "Q — 歷史事實（Shopify 季度新聞稿，SEC 8-K 附件 99.1；SEC XBRL；逐列來源。百萬美元，US GAAP；GMV、MRR 為公司 KPI）", BOLD)
put(Q, "A2", "季別＝曆年季（Q4'24＝2024-12 季 … Q3'26＝2026-09 季）。L＝FY2025（Q1'25–Q4'25）、M＝Q1'26–Q3'26 實績、N＝近四季（Q4'25–Q3'26）、O＝Q4'26 預測（Seg 頁與 In 頁；分部營收成本率＝Q4'25 成本率 x（Q1'26–Q3'26 ÷ Q1'25–Q3'25 成本率））、P＝FY2026E（M＋O）；MRR 與放款餘額為期末值（L／M／N 取期末、P＝O）。"
         "營收成本＝訂閱＋商家；營業費用＝銷售及行銷＋研究及開發＋一般及行政＋交易與放款損失；自由現金流＝營業現金流 − 資本支出（同公司定義；2026-04 起商家預支款現金流改列投資活動）。全文逐列見 data/facts_shopify.csv。", None)
QH = ["鍵", "指標", "單位"] + [f"{q}（{e}）" for q, e in zip(FN.QS, FN.QEND)] + ["FY2025", "Q1'26–Q3'26", "近四季", "Q4'26E", "FY2026E", "標記", "來源", "來源誘因"]
for j, h in enumerate(QH):
    put(Q, f"{L(j+1)}3", h, BOLD, HDR)
QC = {q: L(4 + i) for i, q in enumerate(FN.QS)}   # D..K
cD, cE, cF, cG, cH, cI, cJ, cK = (L(4 + i) for i in range(8))
QLAB2 = {"cor": "營收成本（＝訂閱＋商家；Derived）", "gp": "毛利（Derived）", "opx": "營業費用（＝銷售及行銷＋研究及開發＋一般及行政＋交易與放款損失；Derived）",
         "pbt": "稅前利益（＝營業利益＋營業外淨額；Derived）", "fcf": "自由現金流（＝營業現金流 − 資本支出；Derived，同公司定義）"}
DERQ = {"cor": lambda c: f"={c}{QROW['csub']}+{c}{QROW['cmer']}", "gp": lambda c: f"={c}{QROW['rev']}-{c}{QROW['cor']}",
        "opx": lambda c: f"={c}{QROW['sm']}+{c}{QROW['td']}+{c}{QROW['ga']}+{c}{QROW['tl']}", "pbt": lambda c: f"={c}{QROW['oi']}+{c}{QROW['nonop']}",
        "fcf": lambda c: f"={c}{QROW['ocf']}-{c}{QROW['capex']}"}
for k in QKEYS_ORDER:
    rr = QROW[k]
    put(Q, f"A{rr}", k); put(Q, f"B{rr}", QLAB2.get(k) or FN.QLAB.get(k, k)); put(Q, f"C{rr}", "百萬美元")
    if k in FN.QDATA:
        for q, v in zip(FN.QS, FN.QDATA[k]):
            put(Q, f"{QC[q]}{rr}", v, BLUE, None, "#,##0.0")
    else:
        for q in FN.QS:
            put(Q, f"{QC[q]}{rr}", DERQ[k](QC[q]), None, None, "#,##0.0")
    if k in BAL:
        put(Q, f"L{rr}", f"={cH}{rr}", None, None, "#,##0.0"); put(Q, f"M{rr}", f"={cK}{rr}", None, None, "#,##0.0"); put(Q, f"N{rr}", f"={cK}{rr}", None, None, "#,##0.0")
        put(Q, f"P{rr}", f"=O{rr}", None, None, "#,##0.0")
    else:
        put(Q, f"L{rr}", f"=SUM({cE}{rr}:{cH}{rr})", None, None, "#,##0.0")
        put(Q, f"M{rr}", f"=SUM({cI}{rr}:{cK}{rr})", None, None, "#,##0.0")
        put(Q, f"N{rr}", f"=SUM({cH}{rr}:{cK}{rr})", None, None, "#,##0.0")
        put(Q, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0.0")
    tag = "Derived" if k in DERQ else "Verified"
    put(Q, f"Q{rr}", tag)
    put(Q, f"R{rr}", "由上列 Derived" if tag == "Derived" else "Shopify 季度新聞稿（各季取該季新聞稿三個月欄；網址見 facts_shopify.csv）；SEC XBRL companyfacts")
O_ = lambda k: f"O{QROW[k]}"
QSR = QROW["loans"] + 3
put(Q, f"A{QSR}", "單點事實（facts_shopify.py 的 SINGLE；數值＝D 欄）", BOLD)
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
# Seg 頁：分部營收、GMV 與 MRR（季度實績）與 Q4'26E
# =====================================================================================
SE_ = S["Seg"]
SEGK = ["gmv", "mrr", "sub", "mer", "srev"]
SGR = {k: 4 + i for i, k in enumerate(SEGK)}
SEGQ = {"gmv": "gmv", "mrr": "mrr", "sub": "rsub", "mer": "rmer"}
SEGLAB = {"gmv": "GMV（商品交易總額）", "mrr": "MRR（月經常性營收，期末）", "sub": "訂閱解決方案營收", "mer": "商家解決方案營收", "srev": "合併營收（分部合計）"}
put(SE_, "A1", "Seg — 報告分部（訂閱解決方案、商家解決方案；百萬美元）與 KPI（GMV、MRR）。C–J＝Q4'24–Q3'26 季度實績（引用 Q 頁），K＝FY2024（Hist 頁）、L＝FY2025、M＝Q1'26–Q3'26、N＝Q4'25÷Q3'25 季節性、O＝Q4'26E、P＝FY2026E", BOLD)
put(SE_, "A2", "Q4'26E 規則：各列＝Q3'26 x (Q4'25 ÷ Q3'25) x (1＋h_q4)（最新季 x 上年同期季節性）。MRR 為期末值（L、M 取期末，P＝O）。")
SH = ["鍵", "項目"] + list(FN.QS) + ["FY2024", "FY2025", "Q1'26–Q3'26", "Q4÷Q3 季節性（2025）", "Q4'26E", "FY2026E", "標記", "來源"]
for j, h in enumerate(SH):
    put(SE_, f"{L(j+1)}3", h, BOLD, HDR)
RC = {q: L(3 + i) for i, q in enumerate(FN.QS)}   # C..J
HYK = {"gmv": "y_gmv", "mrr": "y_mrr", "sub": "y_rsub", "mer": "y_rmer"}
for k in SEGK:
    rr = SGR[k]
    put(SE_, f"A{rr}", k); put(SE_, f"B{rr}", SEGLAB[k])
    if k != "srev":
        for q in FN.QS:
            put(SE_, f"{RC[q]}{rr}", f"=Q!{QC[q]}{QROW[SEGQ[k]]}", None, None, "#,##0.0")
        put(SE_, f"Q{rr}", "Verified"); put(SE_, f"R{rr}", "引用 Q 頁（Shopify 季度新聞稿）；FY2024 引用 Hist 頁")
        put(SE_, f"K{rr}", f"=Hist!D{{HY_{k}}}", None, None, "#,##0.0")
        put(SE_, f"N{rr}", f"=G{rr}/F{rr}-1", None, None, "0.0%")
        put(SE_, f"O{rr}", f"=J{rr}*(1+N{rr})*(1+{I('h_q4')})", None, None, "#,##0.0")
    else:
        for c in [RC[q] for q in FN.QS] + ["K", "O"]:
            put(SE_, f"{c}{rr}", f"={c}{SGR['sub']}+{c}{SGR['mer']}", None, None, "#,##0.0")
        put(SE_, f"Q{rr}", "Derived")
    if k == "mrr":
        put(SE_, f"L{rr}", f"=G{rr}", None, None, "#,##0.0"); put(SE_, f"M{rr}", f"=J{rr}", None, None, "#,##0.0"); put(SE_, f"P{rr}", f"=O{rr}", None, None, "#,##0.0")
    else:
        put(SE_, f"L{rr}", f"=SUM(D{rr}:G{rr})", None, None, "#,##0.0")
        put(SE_, f"M{rr}", f"=SUM(H{rr}:J{rr})", None, None, "#,##0.0")
        put(SE_, f"P{rr}", f"=M{rr}+O{rr}", None, None, "#,##0.0")
rr = SGR["srev"] + 2
SEGCHK = rr
put(SE_, f"A{rr}", "檢查：分部合計 − Q 頁合併營收（Q4'24–Q3'26 各季）")
for q in FN.QS:
    put(SE_, f"{RC[q]}{rr}", f"={RC[q]}{SGR['srev']}-Q!{QC[q]}{QROW['rev']}", None, None, "0.000")
rr += 1
SEG_EB_CHK = rr
put(SE_, f"A{rr}", "檢查：FY2024 分部合計 − Hist 頁 FY2024 營收；FY2025 分部合計 − Hist 頁 FY2025 營收")
put(SE_, f"K{rr}", f"=K{SGR['srev']}-Hist!D4", None, None, "0.000"); put(SE_, f"L{rr}", f"=L{SGR['srev']}-Hist!E4", None, None, "0.000")
SE_.column_dimensions["B"].width = 40
# Q 頁 Q4'26 預測（O 欄）
put(Q, O_("rsub"), f"=Seg!O{SGR['sub']}", None, None, "#,##0.0")
put(Q, O_("rmer"), f"=Seg!O{SGR['mer']}", None, None, "#,##0.0")
put(Q, O_("rev"), f"={O_('rsub')}+{O_('rmer')}", None, None, "#,##0.0")
put(Q, O_("gmv"), f"=Seg!O{SGR['gmv']}", None, None, "#,##0.0")
put(Q, O_("mrr"), f"=Seg!O{SGR['mrr']}", None, None, "#,##0.0")
put(Q, O_("csub"), f"={O_('rsub')}*H{QROW['csub']}/H{QROW['rsub']}*(M{QROW['csub']}/M{QROW['rsub']})/(SUM(E{QROW['csub']}:G{QROW['csub']})/SUM(E{QROW['rsub']}:G{QROW['rsub']}))", None, None, "#,##0.0")
put(Q, O_("cmer"), f"={O_('rmer')}*H{QROW['cmer']}/H{QROW['rmer']}*(M{QROW['cmer']}/M{QROW['rmer']})/(SUM(E{QROW['cmer']}:G{QROW['cmer']})/SUM(E{QROW['rmer']}:G{QROW['rmer']}))", None, None, "#,##0.0")
put(Q, O_("cor"), f"={O_('csub')}+{O_('cmer')}", None, None, "#,##0.0")
put(Q, O_("gp"), f"={O_('rev')}-{O_('cor')}", None, None, "#,##0.0")
put(Q, O_("opx"), f"={O_('rev')}*{I('opx_q4')}", None, None, "#,##0.0")
put(Q, O_("oi"), f"={O_('gp')}-{O_('opx')}", None, None, "#,##0.0")
put(Q, O_("intinc"), f"={I('fin_net')}/4", None, None, "#,##0.0")
put(Q, O_("nonop"), f"={O_('intinc')}", None, None, "#,##0.0")
put(Q, O_("pbt"), f"={O_('oi')}+{O_('nonop')}", None, None, "#,##0.0")
put(Q, O_("tax"), f"=MAX(0,{O_('pbt')})*{I('tax')}", None, None, "#,##0.0")
put(Q, O_("ni"), f"={O_('pbt')}-{O_('tax')}", None, None, "#,##0.0")
put(Q, O_("da"), f"={cK}{QROW['da']}", None, None, "#,##0.0")
put(Q, O_("sbc"), f"={I('sbc_q4')}", None, None, "#,##0.0")
put(Q, O_("capex"), f"={I('cx_pct')}*{O_('rev')}", None, None, "#,##0.0")
put(Q, O_("loans"), f"={I('loan_k')}*P{QROW['gmv']}", None, None, "#,##0.0")
put(Q, O_("fcf"), f"={O_('ni')}+{O_('da')}+{O_('sbc')}-{O_('capex')}", None, None, "#,##0.0")
for k in ("sm", "td", "ga", "tl", "ocf", "buyb"):
    Q[f"O{QROW[k]}"].value = None; Q[f"P{QROW[k]}"].value = None
put(Q, f"S{QROW['fcf']}", "Q4'26E 自由現金流＝淨利＋折舊攤銷＋股份薪酬 − 資本支出（不含營運資金變動；對照公司指引：與 Q4 2025 的 19.5% 相當）")

# =====================================================================================
# Hist 頁：年度歷史（FY2023–FY2025）
# =====================================================================================
HS = S["Hist"]
put(HS, "A1", "Hist — 年度歷史（FY2023–FY2025；曆年；百萬美元，US GAAP；GMV、MRR、放款餘額為公司 KPI 或年底值）。取自 Q4 2024、Q4 2025 新聞稿年度欄與 10-K FY2025", BOLD)
for j, h in enumerate(["項目", "單位"] + FN.YYR + ["標記", "來源"]):
    put(HS, f"{L(j+1)}3", h, BOLD, HDR)
HR_ = {}
rr = 4
for k, (lab, vals) in FN.YDATA.items():
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "百萬美元")
    for j, v in enumerate(vals):
        put(HS, f"{L(3+j)}{rr}", v, BLUE, None, "#,##0.0")
    put(HS, f"F{rr}", "Verified"); put(HS, f"G{rr}", "Shopify Q4 2024、Q4 2025 新聞稿（SEC 8-K 附件 99.1）年度欄；10-K FY2025")
    rr += 1
put(HS, "H3", "來源誘因", BOLD, HDR)
for k, lab, fn, fm in (("y_cor", "營收成本（＝訂閱＋商家；Derived）", lambda c: f"={c}{HR_['y_csub']}+{c}{HR_['y_cmer']}", "#,##0.0"),
                       ("y_opx", "營業費用（含交易與放款損失、其他營業費用；Derived）", lambda c: f"={c}{HR_['y_sm']}+{c}{HR_['y_td']}+{c}{HR_['y_ga']}+{c}{HR_['y_tl']}+{c}{HR_['y_ox']}", "#,##0.0"),
                       ("y_pbt", "稅前利益（＝營業利益＋營業外淨額；Derived）", lambda c: f"={c}{HR_['y_oi']}+{c}{HR_['y_nonop']}", "#,##0.0"),
                       ("y_fcf", "自由現金流（＝營業現金流 − 資本支出；Derived）", lambda c: f"={c}{HR_['y_ocf']}-{c}{HR_['y_capex']}", "#,##0.0"),
                       ("y_att", "抽成率（商家解決方案營收 ÷ GMV；Derived）", lambda c: f"={c}{HR_['y_rmer']}/{c}{HR_['y_gmv']}", "0.00%"),
                       ("y_csr", "訂閱解決方案營收成本率（Derived）", lambda c: f"={c}{HR_['y_csub']}/{c}{HR_['y_rsub']}", "0.0%"),
                       ("y_cmr", "商家解決方案營收成本率（Derived）", lambda c: f"={c}{HR_['y_cmer']}/{c}{HR_['y_rmer']}", "0.0%"),
                       ("y_opxr", "營業費用占營收（Derived）", lambda c: f"={c}{HR_['y_opx']}/{c}{HR_['y_rev']}", "0.0%"),
                       ("y_loank", "放款餘額占 GMV（Derived）", lambda c: f"={c}{HR_['y_loans']}/{c}{HR_['y_gmv']}", "0.00%"),
                       ("y_etr", "有效稅率（Derived）", lambda c: f"={c}{HR_['y_tax']}/{c}{HR_['y_pbt']}", "0.0%")):
    HR_[k] = rr
    put(HS, f"A{rr}", lab); put(HS, f"B{rr}", "%" if fm.endswith("%") else "百萬美元")
    for c in "CDE":
        put(HS, f"{c}{rr}", fn(c), None, None, fm)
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
rr += 1
put(HS, f"A{rr}", "檢查：營收 − 訂閱 − 商家（FY2023–FY2025）")
for c in "CDE":
    put(HS, f"{c}{rr}", f"={c}{HR_['y_rev']}-{c}{HR_['y_rsub']}-{c}{HR_['y_rmer']}", None, None, "0.000")
HCHK3 = rr
HS.column_dimensions["A"].width = 56
for k in ("gmv", "mrr", "sub", "mer"):
    c_ = SE_[f"K{SGR[k]}"]; c_.value = c_.value.replace("{HY_" + k + "}", str(HR_[HYK[k]]))

# =====================================================================================
# PL 頁
# =====================================================================================
PL = S["PL"]
put(PL, "A1", "PL — 營收分部推導與損益（百萬美元；三情境 A／B／C；FY2023A–FY2025A 合併實績，FY2026E＝前三季實績＋第四季預測，FY2027E–FY2032E 預測）", BOLD)
put(PL, "A2", "命題模組：商家解決方案營收＝GMV x 抽成率 x (1 − 代理式占比增量 x 抽成流失比例)；GMV＝基準 GMV x (1＋代理式占比增量 x 新增需求比例)；代理式占比由 FY2026E 線性走到情境的 FY2032 值。"
             "訂閱解決方案營收＝平均 MRR x 12 x 換算係數（含變動平台費與應用分潤；係數固定在 FY2026E 實績）。分部營收成本率與營業費用率為路徑輸入；營業費用含交易與放款損失。"
             "AI 淨效果（營收）＝代理帶來的新增 GMV x 抽成率 − 代理式 GMV x 抽成率 x 流失比例；毛利層＝營收淨效果 x (1 − 商家營收成本率)。放款餘額＝GMV x 餘額比例，增量進 FCFF。", None)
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


BLOCK = ["gmv_b", "ag_s", "ag_d", "gmv", "ag_gmv", "att", "mer", "mrr", "sub_k", "sub", "rev", "chk_seg", "chk_gmv", "csr", "csub", "cmr", "cmer", "cor", "gp", "gm",
         "opx_r", "opx", "oi", "om", "ebit", "sbc", "da", "capex", "loans", "dloan", "ai_gain", "ai_cede", "ai_rev", "ai_net", "nonop", "pbt", "tax", "ni", "eps"]
LABEL = {"gmv_b": ("基準 GMV（代理式購物增量之前）", "百萬美元"), "ag_s": ("代理式購物占 GMV 比例", "%"), "ag_d": ("代理式占比相對 FY2026E 的增量", "%"),
         "gmv": ("GMV（商品交易總額）", "百萬美元"), "ag_gmv": ("其中經 AI 代理成交的 GMV", "百萬美元"), "att": ("抽成率（商家解決方案營收 ÷ GMV；代理效果前）", "%"),
         "mer": ("商家解決方案營收", "百萬美元"), "mrr": ("MRR（期末）", "百萬美元"), "sub_k": ("訂閱營收 ÷ (平均 MRR x 12)（換算係數）", "倍"),
         "sub": ("訂閱解決方案營收", "百萬美元"), "rev": ("合併營收", "百萬美元"), "chk_seg": ("檢查：分部合計 − 合併營收", "百萬美元"),
         "chk_gmv": ("檢查：GMV − 基準 GMV x (1＋占比增量 x 新增需求比例)", "百萬美元"), "csr": ("訂閱解決方案營收成本率", "%"), "csub": ("營收成本：訂閱解決方案", "百萬美元"),
         "cmr": ("商家解決方案營收成本率", "%"), "cmer": ("營收成本：商家解決方案", "百萬美元"), "cor": ("營收成本合計", "百萬美元"), "gp": ("毛利", "百萬美元"), "gm": ("毛利率", "%"),
         "opx_r": ("營業費用占營收（含交易與放款損失）", "%"), "opx": ("營業費用（含交易與放款損失；預測年＝代理效果前營收 x 費用率）", "百萬美元"), "oi": ("營業利益（US GAAP；含股份薪酬）", "百萬美元"),
         "om": ("營業利益率", "%"), "ebit": ("EBIT（DCF 用＝營業利益；股份薪酬計為費用）", "百萬美元"), "sbc": ("股份基礎薪酬（營業利益內含；加回對照用）", "百萬美元"),
         "da": ("折舊與攤銷", "百萬美元"), "capex": ("資本支出", "百萬美元"), "loans": ("放款與商家預支款餘額（期末）", "百萬美元"), "dloan": ("放款餘額增加", "百萬美元"),
         "ai_gain": ("AI 代理帶來的新增 GMV 的抽成營收（受益）", "百萬美元"), "ai_cede": ("代理式 GMV 上流失的抽成營收（侵蝕）", "百萬美元"),
         "ai_rev": ("AI 淨效果（營收層：受益 − 侵蝕）", "百萬美元"), "ai_net": ("AI 淨效果（毛利層：營收淨效果 x (1 − 商家營收成本率)）", "百萬美元"),
         "nonop": ("營業外淨額（實績年含股權投資公允價值損益；預測年＝In 頁 fin_net）", "百萬美元"), "pbt": ("稅前利益", "百萬美元"),
         "tax": ("所得稅", "百萬美元"), "ni": ("稅後淨利", "百萬美元"), "eps": ("EPS（淨利 ÷ 評價日股數，美元／股；不預測買回）", "美元")}
PCT = {"ag_s", "ag_d", "att", "csr", "cmr", "gm", "opx_r", "om"}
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
            for k_, hk in (("gmv_b", "y_gmv"), ("gmv", "y_gmv"), ("mer", "y_rmer"), ("sub", "y_rsub"), ("rev", "y_rev"), ("mrr", "y_mrr"), ("csub", "y_csub"), ("cmer", "y_cmer"),
                           ("opx", "y_opx"), ("oi", "y_oi"), ("sbc", "y_sbc"), ("da", "y_da"), ("capex", "y_capex"), ("loans", "y_loans"), ("nonop", "y_nonop"), ("tax", "y_tax")):
                f[k_] = f"={HY(hc, hk)}"
        elif j == 3:
            for k_, qk in (("gmv_b", "gmv"), ("gmv", "gmv"), ("mer", "rmer"), ("sub", "rsub"), ("rev", "rev"), ("mrr", "mrr"), ("csub", "csub"), ("cmer", "cmer"),
                           ("opx", "opx"), ("oi", "oi"), ("sbc", "sbc"), ("da", "da"), ("capex", "capex"), ("loans", "loans"), ("nonop", "nonop"), ("tax", "tax")):
                f[k_] = f"=Q!P{QROW[qk]}"
            f["ag_s"] = f"={I('ag26')}"; f["ag_d"] = 0
        else:
            f["gmv_b"] = f"={p}{R['gmv_b']}*(1+{path('g_gmv27', 'g_gmv32', c)})"
            f["ag_s"] = f"={I('ag26')}+({scn(s, 'agp')}-{I('ag26')})*{c}${TR}/6"
            f["ag_d"] = f"={c}{R['ag_s']}-{I('ag26')}"
            f["gmv"] = f"={c}{R['gmv_b']}*(1+{c}{R['ag_d']}*{scn(s, 'agu')})"
            f["att"] = f"={path('att27', 'att32', c)}"
            f["mer"] = f"={c}{R['gmv']}*{c}{R['att']}*(1-{c}{R['ag_d']}*{scn(s, 'agc')})"
            f["mrr"] = f"={p}{R['mrr']}*(1+{path('mg27', 'mg32', c)})"
            f["sub_k"] = f"=$F{R['sub_k']}"
            f["sub"] = f"=({p}{R['mrr']}+{c}{R['mrr']})/2*12*{c}{R['sub_k']}"
            f["rev"] = f"={c}{R['sub']}+{c}{R['mer']}"
            f["csr"] = f"={path('cs27', 'cs32', c)}"; f["csub"] = f"={c}{R['sub']}*{c}{R['csr']}"
            f["cmr"] = f"={path('cm27', 'cm32', c)}"; f["cmer"] = f"={c}{R['mer']}*{c}{R['cmr']}"
            f["opx_r"] = f"=$F{R['opx_r']}+({I('opx32')}-$F{R['opx_r']})*{c}${TR}/6"
            f["opx"] = f"=({c}{R['rev']}-{c}{R['ai_rev']})*{c}{R['opx_r']}"
            f["oi"] = f"={c}{R['gp']}-{c}{R['opx']}"
            f["sbc"] = f"={I('sbc_pct')}*{c}{R['rev']}"
            f["da"] = f"={I('da_pct')}*{c}{R['rev']}"
            f["capex"] = f"={I('cx_pct')}*{c}{R['rev']}"
            f["loans"] = f"={I('loan_k')}*{c}{R['gmv']}"
            f["ai_gain"] = f"=({c}{R['gmv']}-{c}{R['gmv_b']})*{c}{R['att']}"
            f["ai_cede"] = f"={c}{R['gmv']}*{c}{R['att']}*{c}{R['ag_d']}*{scn(s, 'agc')}"
            f["ai_rev"] = f"={c}{R['ai_gain']}-{c}{R['ai_cede']}"
            f["ai_net"] = f"={c}{R['ai_rev']}*(1-{c}{R['cmr']})"
            f["nonop"] = f"={I('fin_net')}"
            f["tax"] = f"=MAX(0,{c}{R['pbt']})*{I('tax')}"
        if j <= 3:
            f["att"] = f"={c}{R['mer']}/{c}{R['gmv']}"
            f["csr"] = f"={c}{R['csub']}/{c}{R['sub']}"
            f["cmr"] = f"={c}{R['cmer']}/{c}{R['mer']}"
            f["opx_r"] = f"={c}{R['opx']}/{c}{R['rev']}"
            if j >= 1:
                f["sub_k"] = f"={c}{R['sub']}/(({p}{R['mrr']}+{c}{R['mrr']})/2*12)"
        if j >= 3:
            f["ag_gmv"] = f"={c}{R['gmv']}*{c}{R['ag_s']}"
            f["eps"] = f"={c}{R['ni']}/{I('sh_val')}"
        if j >= 1:
            f["dloan"] = f"={c}{R['loans']}-{p}{R['loans']}"
            f["chk_seg"] = f"={c}{R['sub']}+{c}{R['mer']}-{c}{R['rev']}"
            f["chk_gmv"] = (f"={c}{R['gmv']}-{c}{R['gmv_b']}*(1+{c}{R['ag_d']}*{scn(s, 'agu')})" if j >= 4 else f"={c}{R['gmv']}-{c}{R['gmv_b']}")
        f["cor"] = f"={c}{R['csub']}+{c}{R['cmer']}"
        f["gp"] = f"={c}{R['rev']}-{c}{R['cor']}"
        f["gm"] = f"={c}{R['gp']}/{c}{R['rev']}"
        f["om"] = f"={c}{R['oi']}/{c}{R['rev']}"
        f["ebit"] = f"={c}{R['oi']}"
        f["pbt"] = f"={c}{R['oi']}+{c}{R['nonop']}"
        f["ni"] = f"={c}{R['pbt']}-{c}{R['tax']}"
        for k, v in f.items():
            cell = put(PL, f"{c}{R[k]}", v)
            cell.number_format = ("0.00%" if k == "att" else "0.0%") if k in PCT else ("0.000" if k == "sub_k" else ("0.00" if k == "eps" else "#,##0.0"))
REVB = PR["B"]["rev"]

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
           ("cogs", "營業成本（營收成本）", "百萬美元", lambda c, j: f"={c}{RB['cor']}"), ("gp", "毛利", "百萬美元", lambda c, j: f"={c}{RB['gp']}"), ("gm", "毛利率", "%", lambda c, j: f"={c}{{gp}}/{c}{{rev}}"),
           ("opx", "營業費用", "百萬美元", lambda c, j: f"={c}{RB['opx']}"), ("oi", "營業利益", "百萬美元", lambda c, j: f"={c}{RB['oi']}"),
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
put(PL, f"A{row}", "標準損益表口徑：US GAAP 合併；實績年與 FY2026E 淨利含股權投資（Affirm、Global-E、Klaviyo 等）公允價值損益，波動大，預測年不預測。營業費用＝銷售及行銷＋研究及開發＋一般及行政＋交易與放款損失（FY2023 另含物流事業減損 1,340）。EPS＝淨利 ÷ 評價日股數（不預測買回）。")
row += 2
PLSUM = row
put(PL, f"A{row}", "分部對帳（三情境 × FY2024A–FY2032E；差額，百萬美元）", BOLD)
row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：分部合計 − 合併營收（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_seg']})" for c in CL[1:]) + ")", None, None, "0.000")
    row += 1
for s in "ABC":
    put(PL, f"A{row}", f"情境 {s}：GMV 推導核對（絕對值最大者）")
    put(PL, f"C{row}", "=MAX(" + ",".join(f"ABS({c}{PR[s]['chk_gmv']})" for c in CL[1:]) + ")", None, None, "0.000")
    row += 1
PL.column_dimensions["A"].width = 66

# =====================================================================================
# DCF 頁
# =====================================================================================
DC = S["DCF"]
put(DC, "A1", "DCF — 無槓桿自由現金流（FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加 − Shopify Capital 放款餘額增加；股份薪酬已計為費用、不加回；虧損年度不認列稅盾）", BOLD)
put(DC, "A2", "金額百萬美元。期中折現；FY2026 只計評價日（2026-09-30）之後的第四季 stub（Q 頁 O 欄：營業利益、折舊、資本支出、放款餘額增加）。放款增量以 In 頁 loan_in 控制（基準扣入；公司自由現金流定義不扣）。不預測股權投資損益（股權投資在股權橋以帳面加入）。NOPAT＝EBIT − MAX(0, EBIT) x 稅率（DCF 規格 v1.1）。收支關卡取全年 FCFF。", None)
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
    for k, lab in (("oi", "EBIT（營業利益；股份薪酬計為費用；不含利息與一次性收入）"), ("nopat", "NOPAT＝EBIT − MAX(0, EBIT) × 稅率（虧損年度不認列稅盾）"), ("da", "＋折舊攤銷"), ("dl", "− Shopify Capital 放款餘額增加 x loan_in"),
                   ("cx", "− 資本支出"), ("wc", "− 營運資金增加"), ("fcff", "FCFF"),
                   ("stub", "FY2026 第四季 stub FCFF（Q4 EBIT 稅後 ＋ 折舊攤銷 − Q4 資本支出 − Q4 放款餘額增加）"), ("pv", "FCFF 現值（FY2026 取 stub）"), ("int", "稅後淨利息（只算有息債務利息 x 稅前負債成本 x (1 − 稅率)；未計現金利息收入，故偏保守）"),
                   ("div", "股利（Shopify 不發股利＝每股股利 x 流通股數）"), ("gap", "收支差：FCFF − 稅後利息 − 股利")):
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
        put(DC, f"{c}{rows['dl']}", f"=PL!{c}{R['dloan']}*{I('loan_in')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['cx']}", f"=PL!{c}{R['capex']}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['wc']}", f"=(PL!{c}{R['rev']}-PL!{p}{R['rev']})*{I('wc_k')}", None, None, "#,##0.0")
        put(DC, f"{c}{rows['fcff']}", f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['dl']}-{c}{rows['cx']}-{c}{rows['wc']}", None, None, "#,##0.0")
        if j == 3:
            put(DC, f"{c}{rows['stub']}", f"=Q!O{QROW['oi']}-MAX(0,Q!O{QROW['oi']})*{I('tax')}+Q!O{QROW['da']}-Q!O{QROW['capex']}-(Q!O{QROW['loans']}-Q!K{QROW['loans']})*{I('loan_in')}", None, None, "#,##0.0")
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
put(CF, "A2", "FCFF 取 DCF 頁（全年，不扣 stub；FY2026 含前三季實績期間，扣 Shopify Capital 放款增量）；股利＝0（Shopify 不發股利）；買回屬可裁量，不計入（2026 年前三季買回 2,473）。Shopify 無有息債務，稅後利息＝0。")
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
put(V, "A2", "DCF 為標準 FCFF 版（個股DCF標準規格 v1.1.4），評價日 2026-09-30，推到目標時點。股權橋＝EV＋現金與有價證券（含長期）＋股權投資 x 計入比例 − 有息債務（Shopify 為 0）。Comparable 主腿（G6）以同業中位 P/S 乘相對倍數乘目標時點 TTM 營收（FY2026E 與 FY2027E 依已過天數加權），除以基本流通股數（同業市值口徑一致；不加淨現金）。五級評等：> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空；先看收支關卡。", None)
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
               ("tvsh", "永續價值占 EV（EV ≤ 0 時顯示 N/M）"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見 EV 列）"), ("ncash", "＋現金、有價證券與長期投資（2026-09-30）"),
               ("inv", "＋股權及其他投資與權益法投資 x 計入比例（In 頁 inv_k）"), ("debt", "− 有息債務（Shopify 無）"), ("eqv", "股權價值"), ("shv", "每股價值（美元，評價日）"), ("shvf", "加權用每股價值（美元，評價日；以加權用 EV 計）"),
               ("nonop_ps", "其中非營運資產每股（美元；現金＋股權投資 − 債務）"), ("dcf12", "DCF 情境價值推到 12 個月後（美元；加權用每股價值 x (1+ke) − 股利）"),
               ("tvck", "終值假設是否自洽（DCF 規格 v1.1 檢查列）：終端年（FY2032）EBIT 為正且情境企業價值排序 A≥B≥C")):
    VR[k] = r; put(V, f"A{r}", lab); r += 1
r += 1
put(V, f"A{r}", "0.0 Comparable 主腿：同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 股數（G6，與 PS／PSG 相對值同口徑）", BOLD); r += 1
for k, lab in (("ps_med", f"同業中位 P/S（{PXD} 現價口徑，取 In 頁；Val 同業表逐家列出、資料日早於現價日者標逾期）"), ("ps_x", "主腿倍數＝同業中位 P/S x 相對倍數（relmult_hist 同口徑讀數）"),
               ("ttm_el", "目標日在 FY2027 內已過比例（TTM＝比例 x FY2027E ＋ (1 − 比例) x FY2026E）"), ("rel", "相對倍數（歷史 PS 讀數與 PSG 讀數〔TTM 成長比〕幾何平均，Derived）")):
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
               ("rm_fg", "　前瞻成長比（只留紀錄，不進目標價也不作敏感度；共識 FY2027E 營收年增：本公司 ÷ 同業中位，In 頁 pfg_shop、rm_pgf）"), ("rm_fpsg", "　前瞻 PSG 讀數（PSG 歷史中位 x 前瞻成長比；兩邊口徑不同，只留紀錄）"), ("rm_frel", "　前瞻版相對倍數＝√(PS 讀數 x 前瞻 PSG 讀數)（只留紀錄）")):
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
VR["ai_B"] = r; put(V, f"A{r}", "AI 淨效果（毛利層：代理帶來的新增抽成 − 代理式 GMV 上流失的抽成，x (1 − 商家營收成本率)）FY2032E：A／B／C（百萬美元）"); r += 1
VR["ai_net"] = r; put(V, f"A{r}", "AI 淨效果（營收層）FY2032E：A／B／C（百萬美元）"); r += 1
VR["ai_tp"] = r; put(V, f"A{r}", "AI 淨效果 FY2032E：情境 A − 情境 C（百萬美元）"); r += 1
VR["kl_B"] = r; put(V, f"A{r}", "代理式 GMV 上流失的抽成營收 FY2032E：A／B／C（百萬美元）"); r += 1
VR["kn_B"] = r; put(V, f"A{r}", "FY2032E 營業利益率：A／B／C"); r += 1
VR["ai_ref"] = r; put(V, f"A{r}", "GMV 與抽成：FY2032E GMV（B＝百萬美元，情境 B）、經代理成交的 GMV（C）、商家解決方案營收占合併營收（D）"); r += 1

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
NONOP_KEYS = ("ncash", "inv", "debt")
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
    put(V, f"{c}{VR['ncash']}", f"={I('cash_c')}+{I('ms')}+{I('lti')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['inv']}", f"=({I('eqinv')}+{I('eqm')})*{I('inv_k')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['debt']}", f"=-{I('debt0')}", None, None, "#,##0.0")
    put(V, f"{c}{VR['eqv']}", f"={c}{VR['ev']}+{nsum}", None, None, "#,##0.0")
    put(V, f"{c}{VR['shv']}", f"={c}{VR['eqv']}/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['shvf']}", f"=({c}{VR['evf']}+{nsum})/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['nonop_ps']}", f"=({nsum})/{I('sh_val')}", None, None, "0.00")
    put(V, f"{c}{VR['dcf12']}", f"={c}{VR['shvf']}*(1+$B${VR['ke']})^{Tyrs}-{I('dps0')}*{Tyrs}", None, None, "0.00")
    put(V, f"{c}{VR['ttm_t']}", f"=$B${VR['ttm_el']}*PL!{CL[4]}{R['rev']}+(1-$B${VR['ttm_el']})*PL!{CL[3]}{R['rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ps_eq']}", f"=$B${VR['ps_x']}*{c}{VR['ttm_t']}", None, None, "#,##0")
    put(V, f"{c}{VR['ps_ps']}", f"={c}{VR['ps_eq']}/{I('sh_ps')}", None, None, "0.00")
    put(V, f"B{VR['t_' + s]}", f"={I('w_dcf')}*{c}{VR['dcf12']}+(1-{I('w_dcf')})*{c}{VR['ps_ps']}", None, None, "0.00")
    put(V, f"B{VR['gate_' + s]}", f"=CF!{c}{CFR['gate']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_B']}", f"=PL!{CL[9]}{R['ai_net']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['ai_net']}", f"=PL!{CL[9]}{R['ai_rev']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kl_B']}", f"=PL!{CL[9]}{R['ai_cede']}", None, None, "#,##0.0")
    put(V, f"{c}{VR['kn_B']}", f"=PL!{CL[9]}{R['om']}", None, None, "0.0%")
_ebt = [f"PL!{CL[9]}{PR[s]['ebit']}" for s in "ABC"]
put(V, f"B{VR['tvck']}", f'=IF(AND({_ebt[0]}>0,{_ebt[1]}>0,{_ebt[2]}>0,B{VR["ev"]}>=C{VR["ev"]},C{VR["ev"]}>=D{VR["ev"]}),"自洽","終值假設不自洽：該情境 DCF 不作估值依據")')
put(V, f"B{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['gmv']}", None, None, "#,##0")
put(V, f"C{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['ag_gmv']}", None, None, "#,##0")
put(V, f"D{VR['ai_ref']}", f"=PL!{CL[9]}{PR['B']['mer']}/PL!{CL[9]}{PR['B']['rev']}", None, None, "0.0%")
put(V, f"B{VR['own_ps']}", f"={I('px')}*{I('sh_out')}/Q!N{QROW['rev']}", None, None, "0.00")
put(V, f"B{VR['own_ratio']}", f"=B{VR['own_ps']}/B{VR['ps_med']}", None, None, "0.00")
put(V, f"B{VR['own_rerate']}", f"=B{VR['tpcomp']}/B{VR['px']}-1", None, None, "0.0%")
put(V, f"B{VR['own_pe']}", f"=IF(PL!{CL[4]}{PR['B']['eps']}<=0,\"不適用（EPS 非正）\",B{VR['px']}/PL!{CL[4]}{PR['B']['eps']})", None, None, "0.0")
for k_, v_, f_ in (("rm_geo", RMG["geo_base"], "0.000"), ("rm_ps", RMG["ps_reading"], "0.000"), ("rm_psg", RMG["psg_reading"], "0.000"), ("rm_g", RMG["growth_ratio"]["value"], "0.000"),
                   ("rm_cg", RMG["growth_ratio"]["company_g"], "0.0%"), ("rm_pg", RMG["growth_ratio"]["peer_median_g"], "0.0%"), ("rm_div", RMG["divergence"], "0.0%")):
    put(V, f"B{VR[k_]}", v_, BLUE, None, f_)
put(V, f"B{VR['rm_fg']}", f"={I('pfg_shop')}/{I('rm_pgf')}", None, None, "0.000")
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
notes = {"tpdcf": "三情境 DCF 推到目標時點（無股利），依權重 25／50／25 加權", "tpcomp": "同業中位 P/S x 相對倍數 x 目標時點 TTM 營收 ÷ 基本流通股數；情境加權（G6 主腿）",
         "tp": "DCF 與 Comparable 依 In 頁權重加權", "px": f"SHOP {PXD} 收盤（NASDAQ，Yahoo Finance 日線，單一來源）", "cons": "StockAnalysis（頁面價格日 2026-11-13，逾期）：55 位分析師平均；只作對照",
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
for k, lab in (("px", "現價（美元）"), ("eqt", "現價隱含股權價值（百萬美元）"), ("evr", "現價隱含企業價值 EV（扣現金、有價證券與股權投資 x 計入比例，加有息債務）"), ("ev0", "EV(m＝0)"), ("ev1", "EV(m＝1)"),
               ("m1", "現價隱含 FY2028–FY2032 EBIT 利益率"), ("m0", "模型情境 B FY2028–FY2032 平均 EBIT 利益率"), ("sps", "Comparable：現價 ÷ 模型每股價值"), ("smul", "Comparable 主腿：現價隱含 P/S（現價市值 ÷ 目標時點 TTM 營收）"),
               ("smod", "Comparable 主腿：模型 P/S（同業中位 x 相對倍數）"), ("rv0", "模型情境 B FY2028 營收（百萬美元）"), ("w0", "模型 WACC")):
    RVR[k] = r; put(RV, f"A{r}", lab); r += 1
RBd, DB = PR["B"], DR["B"]
yrs_c = [CL[5], CL[6], CL[7], CL[8], CL[9]]
put(RV, f"B{RVR['px']}", f"={I('px')}", None, None, "0.00")
put(RV, f"B{RVR['eqt']}", f"=Val!B{VR['emkt']}", None, None, "#,##0")
put(RV, f"B{RVR['evr']}", f"=B{RVR['eqt']}-{I('cash_c')}-{I('ms')}-{I('lti')}-({I('eqinv')}+{I('eqm')})*{I('inv_k')}+{I('debt0')}", None, None, "#,##0")


def ev_expr(m):
    parts = [f"SUM(DCF!{CL[3]}{DB['pv']}:{CL[4]}{DB['pv']})"]
    for c in yrs_c:
        parts.append(f"(({m})*PL!{c}{RBd['rev']}*(1-{I('tax')})+DCF!{c}{DB['da']}-DCF!{c}{DB['dl']}-DCF!{c}{DB['cx']}-DCF!{c}{DB['wc']})*DCF!{c}$7")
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
put(RV, f"A{r}", f'="現價隱含 FY2028–FY2032 EBIT 利益率約 "&TEXT(B{RVR["m1"]},"0.0%")&"，模型情境 B 平均 "&TEXT(B{RVR["m0"]},"0.0%")&"；現價隱含企業價值 "&TEXT(B{RVR["evr"]},"#,##0")&" 百萬美元，現價 P/S 約 "&TEXT(B{RVR["smul"]},"0.00")&" 倍（Comparable 主腿 "&TEXT(B{RVR["smod"]},"0.00")&" 倍）。"')
RV.column_dimensions["A"].width = 90

# =====================================================================================
# Recon
# =====================================================================================
RC_ = S["Recon"]
put(RC_, "A1", "Recon — 公司指引、市場共識與模型的差距、反解（公司指引與共識＝Interested-party，只作對照，不進基準）", BOLD)
put(RC_, "A2", "公司指引（Q3 2026 新聞稿，2026-11-03）：Q4 2026 營收年增「低三十幾 %」、毛利年增「高二十幾 %」、營業費用占營收 29%–30%、股份薪酬 155、自由現金流利益率與 Q4 2025（19.5%）相當。共識：StockAnalysis（頁面更新 2026-11-05）。", None)
for j, h in enumerate(["項目", "年度", "模型情境 B", "指引或共識", "差距（模型 ÷ 對照 − 1）", "說明"]):
    put(RC_, f"{L(j+1)}4", h, BOLD, HDR)
RCR = {}
r = 5
for k, lab, yr, mod, cons, note, fm in (("q4rev", "Q4'26 營收年增", "Q4'26E", f"=Q!O{QROW['rev']}/Q!H{QROW['rev']}-1", f"={I('g_q4rev')}", "對照公司指引「低三十幾 %」（取 32% 讀數；Interested-party）", "0.0%"),
                                        ("q4gp", "Q4'26 毛利年增", "Q4'26E", f"=Q!O{QROW['gp']}/Q!H{QROW['gp']}-1", "=0.28", "對照公司指引「高二十幾 %」（取 28% 讀數）", "0.0%"),
                                        ("q4fcf", "Q4'26 自由現金流利益率（Q4 不含營運資金變動）", "Q4'26E", f"=Q!O{QROW['fcf']}/Q!O{QROW['rev']}", f"={I('g_q4fcfm')}", "對照公司指引：與 Q4 2025 相當。口徑不同：模型自由現金流扣 Shopify Capital 放款與商家預支款餘額增量，公司定義（2026-04 起改列投資活動）不扣", "0.0%"),
                                        ("rev26", "合併營收", "FY2026E", f"=PL!{CL[3]}{RBd['rev']}", f"={I('cons_rev26')}", "共識：StockAnalysis 平均", "#,##0.0"),
                                        ("rev27", "合併營收", "FY2027E", f"=PL!{CL[4]}{RBd['rev']}", f"={I('cons_rev27')}", "共識：StockAnalysis 摘要框", "#,##0.0"),
                                        ("eps27", "EPS（美元／股）", "FY2027E", f"=PL!{CL[4]}{RBd['eps']}", f"={I('cons_eps27')}", "模型為 GAAP、以評價日股數、不預測買回；共識為非 GAAP（不含股份薪酬與股權投資損益），口徑不同", "0.00")):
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
put(RC_, f"A{r}", "共識平均目標價（StockAnalysis；頁面價格日 2026-11-13）"); put(RC_, f"D{r}", f"={I('cons_tp')}", None, None, "0.00"); put(RC_, f"C{r}", f"=Val!B{VR['tp']}", None, None, "0.00"); put(RC_, f"E{r}", f"=C{r}/D{r}-1", None, None, "0.0%"); put(RC_, f"F{r}", "55 位分析師；中位 180、低 120、高 220")
r += 2
RCR["armc"] = r
put(RC_, f"A{r}", "抽成率與訂閱換算係數：模型 FY2026E 對 FY2025A 實績（Derived；三年明細見本頁下方「抽成率與訂閱換算係數的歷史」）", BOLD); r += 1
for j, h in enumerate(["項目", "年度", "模型情境 B", "實績 FY2025A", "差距（百分點或倍數差）", "說明"]):
    put(RC_, f"{L(j+1)}{r}", h, BOLD, HDR)
r += 1
for k_, lab_, fm_, nt_ in (("att", "抽成率（商家解決方案營收 ÷ GMV）", "0.00%", "FY2024A 2.23%；上升來自 Shopify Payments 滲透率提高（Q3'26 68%，上年 65%）"),
                          ("sub_k", "訂閱換算係數（訂閱營收 ÷ 平均 MRR x 12）", "0.000", "FY2024A 1.216；FY2027E 起固定在 FY2026E 值")):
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
put(RC_, f"A{r}", "主導變數（敏感度最大的營運輸入）"); put(RC_, f"C{r}", SOL["label"] if SOL else "待 sens_shopify.py 反解"); put(RC_, f"F{r}", "取 Sens 頁相對基準絕對值最大者（排除折現率與估值規則參數）")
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
put(V, f"B{VR['gp_gap']}", f"=C{VR['ps_ps']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_sbc']}", f"=Recon!C{SB['shv']}-C{VR['shvf']}", None, None, "0.00")
put(V, f"B{VR['gp_lev']}", f"=-C{VR['nonop_ps']}", None, None, "0.00")
put(V, f"B{VR['gp_rerate']}", f"=B{VR['ps_med']}*(B{VR['rel']}-B{VR['own_ratio']})*{_ttm}/{I('sh_ps')}", None, None, "0.00")
put(V, f"B{VR['gp_mult']}", f"=B{VR['own_ratio']}*B{VR['ps_med']}*{_ttm}/{I('sh_ps')}-(Recon!C{SB['shv']}-C{VR['nonop_ps']})", None, None, "0.00")
put(V, f"B{VR['gp_time']}", f"=C{VR['shvf']}-C{VR['dcf12']}", None, None, "0.00")
put(V, f"B{VR['gp_chk']}", f"=B{VR['gp_sbc']}+B{VR['gp_lev']}+B{VR['gp_rerate']}+B{VR['gp_mult']}+B{VR['gp_time']}-B{VR['gp_gap']}", None, None, "0.000")
put(V, f"B{VR['gp_dcfmult']}", f"=C{VR['dcf12']}*{_sh}/{_ttm}", None, None, "0.00")
for _k in ("gp_sbc", "gp_lev", "gp_rerate", "gp_mult", "gp_time"):
    put(V, f"E{VR[_k]}", {"gp_sbc": "＝Recon 頁加回版每股價值（情境 B，評價日）− 標準 DCF 加權用每股價值（G12 第 3 條）", "gp_lev": "＝−情境 B 非營運資產每股（DCF 含淨債務、P/S 主腿不加）",
                          "gp_rerate": "＝同業中位 P/S x (rel_mult − 現行本公司÷同業中位) x 目標時點 TTM 營收 ÷ 股數；rel_mult＝In 頁相對倍數", "gp_mult": "＝現行 P/S（本公司÷同業中位 x 同業中位）x 目標時點 TTM 營收 ÷ 股數 − 加回版 DCF 企業價值每股（含下限）",
                          "gp_time": "＝加權用每股價值（評價日）− DCF 推到目標時點"}[_k])
RCR["arm"] = r
put(RC_, f"A{r}", "抽成率與訂閱換算係數的歷史（情境 B；實績與 FY2026E 為 Derived）", BOLD)
for c_, h_ in zip("CDEFGH", ("GMV（百萬美元）", "商家解決方案營收", "抽成率", "MRR（期末）", "訂閱營收", "訂閱換算係數")):
    put(RC_, f"{c_}{r}", h_, BOLD)
r += 1
for j_ in (1, 2, 3):
    c9 = CL[j_]
    put(RC_, f"A{r}", YRS[j_])
    for c_, k_, fm_ in (("C", "gmv", "#,##0"), ("D", "mer", "#,##0"), ("E", "att", "0.00%"), ("F", "mrr", "#,##0"), ("G", "sub", "#,##0"), ("H", "sub_k", "0.000")):
        put(RC_, f"{c_}{r}", f"=PL!{c9}{RBd[k_]}", None, None, fm_)
    r += 1
r += 1
r += 1
put(RC_, f"A{r}", "未找到：代理式購物成交 GMV 金額與占比、代理業者對商家的分潤或費率、Shopify Payments 營收金額、各季活躍商家數、內嵌 AI 推論成本、FY2028 共識（見研究包）。")
RC_.column_dimensions["A"].width = 70; RC_.column_dimensions["F"].width = 70

# =====================================================================================
# Sens
# =====================================================================================
SE = S["Sens"]
put(SE, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿重算；加權目標價與 DCF 目標價取自重算後的 Val 頁。", BOLD)
put(SE, "A2", "相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。組合案另列：代理式購物不利／有利組合案、相對倍數只用單一讀數。In 頁改過而未重跑時模型狀態顯示 STALE。", None)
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
SENS_DEF.append(("rel_adj,ps_only", "低", {"rel_adj": RMG["sens"]["ps_only"]}, "相對倍數只用 PS 讀數（歷史相對中位）", f"rel_adj＝{RMG['sens']['ps_only']:.3f}"))
SENS_DEF.append(("rel_adj,psg_only", "高", {"rel_adj": RMG["sens"]["psg_only"]}, "相對倍數只用 PSG 讀數（資料庫 TTM 成長比）", f"rel_adj＝{RMG['sens']['psg_only']:.3f}"))
SENS_DEF.append(("rel_adj,one", "低", {"rel_adj": 1.0}, "相對倍數＝1.00（G16 第 3 節第 5 條診斷案）", "rel_adj＝1.000"))
SENS_DEF.append(("ag_bear", "低", {"agp_B": 0.20, "agc_B": 0.40}, "代理式購物不利組合：情境 B 的代理占比與抽成流失改用情境 C 值（agp_B＝0.20、agc_B＝0.40）", "agp_B、agc_B＝C 值"))
SENS_DEF.append(("ag_bull", "高", {"agu_B": 0.50, "agc_B": 0.05}, "代理式購物有利組合：情境 B 的新增需求比例與抽成流失改用情境 A 值（agu_B＝0.50、agc_B＝0.05）", "agu_B、agc_B＝A 值"))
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
    put(SE, f"G{r}", "重算值（sens_shopify.py）" if cs else "未重算")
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
put(SE, f"A{r}", "模型狀態（CURRENT＝Sens、HTML、README 與本檔輸入一致；STALE＝In 頁已改、須重跑 sens_shopify.py；現價與 rf 不入指紋，每週換價不觸發 STALE）")
put(SE, f"D{r}", f'=IF(ABS(D{SE_FP}-D{SE_FP0})<0.000001,"CURRENT","STALE")')
r += 1
SE_BID = r
_nd = dict(num_inputs)
fp_val = sum(((i_ % 7) + 1) * _nd[k][4] for i_, k in _fpk)
BUILD_ID = "shopify-v%s-%s" % (VER, hashlib.sha1(f"{fp_val:.6f}".encode()).hexdigest()[:10])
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
    DIR_TXT = (f"基準（PS 與 TTM PSG 幾何平均）加權目標價 {_tb:.2f} 美元、上檔空間 {_ub:+.1%}、評等 {_tier(_ub)}；只用 PS 讀數（相對倍數 {RMG['sens']['ps_only']:.3f}）加權目標價 {_tp_:.2f} 美元、上檔空間 {_up_:+.1%}、評等 {_tier(_up_)}。")
DIR_BANNER = ("方向未定（兩讀數評等落在不同級距）：" + DIR_TXT + " 判準於看結果前寫定：兩讀數評等不同級距即標方向未定並列兩讀數，不另換方法；主表仍依規格取基準。") if DIR_UNDET else ""
PB_ = PR["B"]
put(RD, "A1", FX("Shopify（SHOP）個股模型 v" + VER + "｜build_id ", e(f"Sens!D{SE_BID}"), "｜資料截止日 ", T0(I("data_date"), "yyyy-mm-dd"), f"｜成品日 {BUILDDATE.isoformat()}｜股價基準日 ", T0(I("px_date"), "yyyy-mm-dd"),
                 "｜評價日 ", T0(I("val_date"), "yyyy-mm-dd"), "｜目標時點 ", T0(I("tp_date"), "yyyy-mm-dd"), "（本版未預設投資觀點；Tokenomics：不適用）"))
put(RD, "A2", ("方向未定（兩讀數評等不同級距，並列見 A51）。" if DIR_UNDET else "") + "v0.2（2026-12-24）：2027 年 GMV 年增由 22% 改為 25%，用公司自己的歷史比率（次年營收 ÷ 第三季年化）檢查；同業比較的股數改用基本流通股（同業市值也是用基本股數算的）、不再另扣非控制性權益；相對倍數限制在自身近 20 季的最低與最高之間；刪除「歷史過去四季倍數乘前瞻成長比」的敏感度案（一邊過去、一邊前瞻，口徑不合）。前一版：v0.1（2026-12-21，首版）。" f"樣板＝Netflix（版面、檢查與流程，曆年美股口徑）；依 G16 規則與 DCF 標準規格 v1.1.4。會計年度＝曆年：FY2026E＝前三季實績（Q1'26–Q3'26）＋第四季預測。"
              f"市場輸入建置時讀資料檔：SHOP {PXD} 收盤（Yahoo Finance）、美國 10 年期公債 {RF['value']:.2%}（{RF['date']}，{RF['tag']}）、同業中位 P/S 取 {PXD} 現價口徑（{len(PSP['peers'])} 家）、歷史相對倍數方法 v2（geo_base {RMG['geo_base']:.3f}＝PS 讀數 {RMG['ps_reading']:.3f} 與 TTM PSG 讀數 {RMG['psg_reading']:.3f} 幾何平均；成長比兩邊皆 TTM）。"
              "營收拆兩個報告分部：訂閱解決方案（期末 MRR x 12 x 換算係數）與商家解決方案（GMV x 抽成率，含 Shopify Payments）；代理式購物以「占 GMV 比例、其中新增需求比例、抽成流失比例」三個量作用在 GMV 與抽成上。DCF（標準 FCFF，扣 Shopify Capital 放款增量）與 Comparable（同業中位 P/S x 歷史相對倍數 x TTM 營收，G6 主腿）各 50%。")
put(RD, "A3", "命題（營運因果）：(1) 對上投資主軸——軟體地圖「電商平台」次產業，AI 方向「受益」：代理式購物需要代理讀得懂的商店目錄與可被代理呼叫的結帳與支付，Shopify 與模型商合作（共同制定 Google UCP、ChatGPT 與 Gemini 商品目錄接入、Agentic Storefronts），公司稱 Q3'26 來自 AI 的訂單為一年前的 3.3 倍（Interested-party）；"
              "風險是代理把購物入口集中到模型商手上，結帳與支付改走代理方，壓縮平台抽成（OpenAI 2026-03 已收掉 Instant Checkout，改導回商家結帳，方向未定）。"
              "核心問題：GMV 成長（Q3'26 +29%）與抽成率（商家解決方案營收 ÷ GMV 約 2.4%、Payments 滲透率 68%）能否守住，以及高估值隱含的成長是否合理。"
              "(2) 市場定價：現價隱含的 FY2028–FY2032 EBIT 利益率與模型情境 B 的差距見觀察二；現行 P/S 約為同業中位的 9.3 倍，高於本公司歷史相對倍數的最高值（觀察四）。(3) 上檔空間見投資建議列；代理式購物三個量、基準 GMV 年增與抽成率路徑皆為 [Assumed]。")
put(RD, "A4", FX("核心問題的數字：FY2032E AI 淨效果（毛利層：代理帶來的新增抽成 − 代理式 GMV 上流失的抽成，x (1 − 商家營收成本率)）三情境 ", T0(Vv("ai_B"), "#,##0"), "／", T0(Vv("ai_B", "C"), "#,##0"), "／", T0(Vv("ai_B", "D"), "#,##0"),
                 " 百萬美元；營收層 ", T0(Vv("ai_net"), "#,##0"), "／", T0(Vv("ai_net", "C"), "#,##0"), "／", T0(Vv("ai_net", "D"), "#,##0"), "，其中流失的抽成 ",
                 T0(Vv("kl_B"), "#,##0"), "／", T0(Vv("kl_B", "C"), "#,##0"), "／", T0(Vv("kl_B", "D"), "#,##0"), "；FY2032E 營業利益率 ", T0(Vv("kn_B"), "0.0%"), "／", T0(Vv("kn_B", "C"), "0.0%"), "／", T0(Vv("kn_B", "D"), "0.0%"),
                 "；情境 B FY2032E GMV ", T0(Vv("ai_ref"), "#,##0"), " 百萬美元、經代理成交 ", T0(Vv("ai_ref", "C"), "#,##0"), " 百萬美元，商家解決方案占營收 ", T0(Vv("ai_ref", "D"), "0.0%"), "。"))
put(RD, "A5", FX("投資建議：", e(Vv("rec")), "（估值評等 ", e(Vv("val_rating")), "）；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元，上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), " 美元（SHOP，",
                 T0(I("px_date"), "yyyy-mm-dd"), " 收盤）；" + ("方向未定：只用 PS 讀數時評等不同（見 A51）；" if DIR_UNDET else "") + "收支合計（FY2026–FY2030，情境 B）", T0(Vv("gate_B"), "#,##0"), " 百萬美元（", e(Vv("gate_chk")), "）。"))
put(RD, "A6", FX("觀察一：目標價 ", T0(Vv("tp"), "0.00"), "＝DCF ", T0(Vv("tpdcf"), "0.00"), " x ", T0(I("w_dcf"), "0%"), "＋Comparable（P/S 主腿）", T0(Vv("tpcomp"), "0.00"), " x ", e(f'TEXT(1-{I("w_dcf")},"0%")'),
                 "；三情境 ", T0(Vv("t_A"), "0.00"), "／", T0(Vv("t_B"), "0.00"), "／", T0(Vv("t_C"), "0.00"), "（美元）；市場共識目標價 ", T0(Vv("cons"), "0.00"), " 美元（Interested-party，對照）。"))
put(RD, "A7", FX("觀察二：現價隱含企業價值 ", T0(f"RevDCF!B{RVR['evr']}", "#,##0"), " 百萬美元，隱含 FY2028–FY2032 EBIT 利益率 ", T0(f"RevDCF!B{RVR['m1']}", "0.0%"), "，模型情境 B 為 ",
                 T0(f"RevDCF!B{RVR['m0']}", "0.0%"), "；WACC ", T0(Vv("wacc"), "0.00%"), "（美國無風險利率 ", T0(I("rf"), "0.00%"), "、β ", T0(I("beta"), "0.00"), "，無有息債務），永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"), "。"))
put(RD, "A8", FX("觀察三（GMV 與抽成）：情境 B GMV FY2025A ", T0(f"PL!{CL[2]}{PB_['gmv']}", "#,##0"), " → FY2026E ", T0(f"PL!{CL[3]}{PB_['gmv']}", "#,##0"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['gmv']}", "#,##0"),
                 " 百萬美元；抽成率 FY2025A ", T0(f"PL!{CL[2]}{PB_['att']}", "0.00%"), " → FY2026E ", T0(f"PL!{CL[3]}{PB_['att']}", "0.00%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['att']}", "0.00%"),
                 "；期末 MRR FY2026E ", T0(f"PL!{CL[3]}{PB_['mrr']}", "#,##0"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['mrr']}", "#,##0"), "；營業利益率 FY2026E ", T0(f"PL!{CL[3]}{PB_['om']}", "0.0%"), " → FY2032E ", T0(f"PL!{CL[9]}{PB_['om']}", "0.0%"), "。"))
put(RD, "A9", FX("觀察四：Comparable − DCF 落差 ", T0(Vv("gp_gap"), "0.00"), " 美元（情境 B、每股）＝股票薪酬 ", T0(Vv("gp_sbc"), "0.00"), "＋非營運資產 ", T0(Vv("gp_lev"), "0.00"), "＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"),
                 "；本公司現行 P/S ", T0(Vv("own_ps"), "0.00"), " 倍，為同業中位的 ", T0(Vv("own_ratio"), "0.00"), " 倍；Comparable 假設回到 ", T0(Vv("rel"), "0.00"), " 倍（歷史相對倍數）。"))
put(RD, "A10", FX("觀察五（成長）：情境 B 營收年增 FY2026E ", T0(f"PL!{CL[3]}{IX['yoy']}", "0.0%"), "、FY2027E ", T0(f"PL!{CL[4]}{IX['yoy']}", "0.0%"), "、FY2032E ", T0(f"PL!{CL[9]}{IX['yoy']}", "0.0%"),
                  "；FY2027E 營收 ", T0(f"Recon!C{RCR['rev27']}", "#,##0"), " 百萬美元，對共識 ", T0(f"Recon!E{RCR['rev27']}", "+0.0%;-0.0%"), "；Q4'26E 營收年增對公司指引差 ", T0(f"Recon!E{RCR['q4rev']}", "+0.0%;-0.0%"), "、毛利年增差 ", T0(f"Recon!E{RCR['q4gp']}", "+0.0%;-0.0%"), "（百分點）。"))
put(RD, "A11", FX(("方向未定。" if DIR_UNDET else ""), "橫幅：", e(Vv("rec")), "；加權目標價 ", T0(Vv("tp"), "0.00"), " 美元（上檔空間 ", T0(Vv("up"), "+0.0%;-0.0%"), "，現價 ", T0(I("px"), "0.00"), "）；DCF ", T0(Vv("tpdcf"), "0.00"), "、Comparable ", T0(Vv("tpcomp"), "0.00"),
                  " 美元。基準 GMV 年增、抽成率路徑、MRR 年增、代理式購物三個量、營業費用率與永續成長率為 Assumed。"))
put(RD, "A12", FX("落差歸因（情境 B，每股，美元；G12 第 3 條）：Comparable − DCF＝", T0(Vv("gp_gap"), "0.00"), "＝股票薪酬項 ", T0(Vv("gp_sbc"), "0.00"), "＋非營運資產項 ", T0(Vv("gp_lev"), "0.00"),
                  "（DCF 含淨現金與股權投資每股 ", T0(Vv("nonop_ps", "C"), "0.00"), "；P/S 主腿不加）＋相對倍數重估 ", T0(Vv("gp_rerate"), "0.00"), "（由現行本公司÷同業中位 ", T0(Vv("own_ratio"), "0.00"), " 回到 rel_mult ", T0(Vv("rel"), "0.00"),
                  "）＋倍數與口徑 ", T0(Vv("gp_mult"), "0.00"), "＋時點 ", T0(Vv("gp_time"), "0.00"), "；DCF 隱含 P/S ", T0(Vv("gp_dcfmult"), "0.00"), " 倍，Comparable 主腿 P/S ", T0(Vv("ps_x"), "0.00"), " 倍（同業中位 ", T0(Vv("ps_med"), "0.00"), " x 相對倍數 ", T0(Vv("rel"), "0.00"), "）。"))
put(RD, "A13", "情境分化依據：A／B／C 只在代理式購物三個量分化——FY2032 代理式購物占 GMV（10%／10%／20%，由 FY2026E 1% 線性）、其中屬新增需求的比例（50%／25%／10%，其餘為既有通路移轉）、代理式 GMV 上 Shopify 抽成的流失比例（5%／20%／40%）。"
              "基準 GMV 年增、抽成率、MRR、成本率與營業費用率三情境相同。依據：公司稱 AI 帶來的訂單為一年前 3.3 倍、經濟條件與一般訂單相同（Interested-party）；OpenAI 收掉 Instant Checkout、Gemini 2026-09 推出原生結帳（媒體轉述）。分化幅度為判斷，不是觀測值；權重 25／50／25（Assumed）。")
put(RD, "A14", "與標準規格與樣板的偏離：(1) 公司不揭露 Shopify Payments 營收、代理式購物 GMV 與分潤，抽成率以商家解決方案營收 ÷ GMV（Derived）表示，代理效果為 Assumed；(2) 訂閱營收以期末 MRR 年化乘換算係數（FY2026E 固定）推得；"
              "(3) EBIT（DCF）＝GAAP 營業利益（股份薪酬計為費用；交易與放款損失在營業費用內）；FCFF 扣 Shopify Capital 放款與商家預支款餘額增量（公司 2026-04 起把此現金流改列投資活動，自由現金流定義不扣，In 頁 loan_in 可切換）；"
              "(4) 股權橋加上股權及其他投資與權益法投資（Affirm、Global-E、Klaviyo 股權與 Flexport），計入比例 inv_k；無有息債務（可轉債 2025-11 已清償）；(5) 收支關卡期間 FY2026–FY2030；股利為 0、不預測買回；(6) 預測年不預測股權投資公允價值變動與匯率。")
put(RD, "A15", "路線歸屬：Shopify 屬 AI 軟體地圖「電商平台」次產業（AI 方向受益）；模型檔放 software_ai/shopify。整合由主持者依 README.md「整合待辦」處理。")
put(RD, "A16", "已知限制：代理式購物 GMV 金額與占比、代理業者分潤、Shopify Payments 營收、商家數、內嵌 AI 推論成本、FY2028 共識均未找到（見 research_shopify.md）；同業 P/S 中位數受 PayPal、Block 等低成長支付股拉低。")
put(RD, "A17", FX("逾期標示（G2 第 10 條，與現價基準日 ", T0(I("px_date"), "yyyy-mm-dd"), " 相差超過 2 個交易日者）：無風險利率 ", e(Vv("rf_flag")), "；同業 P/S 資料日早於現價日者 ",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家。逾期值仍列入，下次改版更新。"))
put(RD, "A18", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", BOLD)
for j, h in enumerate(["頁", "輸入", "推導量", "因果方向"]):
    put(RD, f"{L(j+1)}19", h, BOLD, HDR)
MAP = [("Seg→Q→PL", "Q3'26 GMV、MRR 與分部營收 x 上年同期季節性（h_q4）", "Q4'26E 與 FY2026E GMV、MRR、分部營收", "最新季水準持平；不外推改善或惡化"),
       ("In→PL", "基準 GMV 年增（g_gmv27、g_gmv32）、代理占比（ag26、agp）與新增需求比例（agu）", "GMV", "基準成長↑或代理新增需求↑→GMV↑"),
       ("In→PL", "抽成率（att27、att32）、代理抽成流失（agc）", "商家解決方案營收", "抽成率↑→營收↑；流失↑→營收↓"),
       ("In→PL", "MRR 年增（mg27、mg32）、訂閱換算係數", "訂閱解決方案營收", "MRR↑→訂閱營收↑"),
       ("In→PL", "分部營收成本率（cs、cm）", "毛利", "商家解決方案毛利率低於訂閱，結構偏向商家則毛利率↓"),
       ("In→PL", "營業費用率路徑（opx32）、放款餘額占 GMV（loan_k）", "營業利益、放款增量", "營運槓桿；GMV↑→放款↑→FCFF↓"),
       ("PL→DCF", "EBIT、折舊、資本支出、營運資金、放款增量", "FCFF 與現值", "FCFF＝NOPAT＋折舊 − 資本支出 − 營運資金增加 − 放款增量"),
       ("DCF／PL→Val", "WACC、永續成長率、同業中位 P/S、相對倍數", "DCF 與 Comparable 目標價、加權目標價", "兩法依權重加權；評等依上檔空間與收支關卡")]
for i_, rowv in enumerate(MAP):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{20+i_}", v)
put(RD, "A29", f"市場資料日期：現價 {PXD} 收盤（SHOP，{FN.PXFILE}，Yahoo Finance，單一來源）；美國 10 年期公債 {RF['value']:.2%}（{RF['date']}，{'美國財政部數據，Advisor Perspectives 轉載' if FN.RF_LOCAL else 'software_ai/data/market_params_' + FN.PX.DATE + '.json，CBOE ^TNX'}）；同業 P/S {PXD}（peer_ps.d/{FN.PX.DATE}/shopify.csv）；β StockAnalysis 5 年 {sg('beta_ss')[1]}、Yahoo Finance 5 年 {sg('beta_yh')[1]}。")
put(RD, "A30", FX("合理性關卡診斷（G3 第 3 條）：DCF 目標價 ", T0(Vv("tpdcf"), "0.00"), " 美元為現價的 ", T0(f"{Vv('tpdcf')}/{Vv('px')}", "0.00"), " 倍（界線 0.25 至 4 倍：",
                  e(f'IF(OR({Vv("tpdcf")}/{Vv("px")}<0.25,{Vv("tpdcf")}/{Vv("px")}>4),"觸發","未觸發")'), "）；DCF 企業價值為負：", e(f'IF({Vv("ev","C")}<0,"是","否")'), "；現價隱含企業價值為負：", e(f'IF(RevDCF!B{RVR["evr"]}<0,"是","否")'),
                  "；評等 ", e(Vv("val_rating")), "（強力評等：", e(f'IF(OR({Vv("val_rating")}="強力買進",{Vv("val_rating")}="強力放空"),"是","否")'), "）；終值自洽檢查：", e(Vv("tvck")), "；永續價值占 EV（情境 B）", T0(Vv("tvsh", "C"), "0.0%"),
                  e(f'IF({Vv("tvsh","C")}>0.8,"（超過 80%，標示）","")'), "。FY2026 營收對共識 ", T0(f"Recon!E{RCR['rev26']}", "+0.0%;-0.0%"), "（10% 界線：",
                  e(f'IF(ABS(Recon!E{RCR["rev26"]})>0.1,"觸發","未觸發")'), "）。診斷：WACC ", T0(Vv("wacc"), "0.00%"), "（β ", T0(I("beta"), "0.00"), " 偏高），DCF 與 Comparable 都低於現價，差距主要來自現行 P/S 遠高於歷史相對倍數（觀察四）與高折現率。"))
put(RD, "A31", "重判觸發點：(1) Q4'26（2027-02 公布）營收年增低於 30% 或 2027 年第一季指引低於 25%；(2) GMV 年增連兩季低於 20%，或商家解決方案營收 ÷ GMV 下降超過 0.1 個百分點；(3) 公司揭露代理式購物 GMV 金額或分潤條件；"
              "(4) 主要模型商（OpenAI、Google）改變結帳與支付歸屬（例如代理方自建支付、向商家收費）；(5) 美國 10 年期公債或 β 大幅變動（WACC 每 1 個百分點對 DCF 影響見 Sens）。")
put(RD, "A32", "風險登錄", BOLD)
for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"]):
    put(RD, f"{L(j+1)}33", h, BOLD, HDR)
RISKS = [("代理把購物入口集中到模型商、壓縮抽成", "是（agc 三情境，5%／20%／40%）", "結帳與支付可能改走代理方；OpenAI、Google 條件未揭露", "Payments 滲透率、商家解決方案營收 ÷ GMV"),
         ("代理式購物只是通路移轉、無新增需求", "是（agu 三情境）", "AI 訂單 3.3 倍但基期小；新增或移轉無法觀測", "GMV 年增、AI 訂單占比揭露"),
         ("GMV 成長放緩", "是（基準 GMV 年增 Sens 低高值）", "Q3'26 GMV +29%，含國際與 B2B 擴張；消費景氣", "季度 GMV 年增"),
         ("Payments 與放款的信用與合規風險", "部分（放款增量扣 FCFF；損失在營業費用）", "Shopify Capital 餘額 2,350（Q3'26）；交易與放款損失占營收約 3–4%", "交易與放款損失、放款餘額"),
         ("Amazon 等平台與自建站競爭", "否（不另建模，反映在 GMV 年增）", "Buy with Prime、MercadoLibre、Sea 各自生態", "商家數（未揭露）、MRR 年增"),
         ("股權投資價值波動", "部分（inv_k 敏感度）", "Affirm、Global-E、Klaviyo 股權以公允價值，季度損益大幅波動", "營業外淨額")]
for i_, rowv in enumerate(RISKS):
    for j, v in enumerate(rowv):
        put(RD, f"{L(j+1)}{34+i_}", v)
put(RD, "A40", f"工作表：README／In／Q／Seg／Hist／PL／DCF／CF／Val／RevDCF／Recon／Sens／Sources。成品 dist/{VDATE}_Shopify個股模型_v{VER}.xlsx 與同名 .html。")
put(RD, "A41", FX("歷史相對倍數（G4，PS 與 PSG，方法 v2）：資料庫 geo_base ", T0(Vv("rm_geo"), "0.000"), "（PS 讀數 ", T0(Vv("rm_ps"), "0.000"), "、PSG 讀數 ", T0(Vv("rm_psg"), "0.000"),
                  "，兩讀數差 ", T0(Vv("rm_div"), "0%"), e(f'IF({Vv("rm_div")}>0.3,"，大於 30%","，未超過 30%")'),
                  f"）為基準相對倍數。TTM 成長比 {_GR['value']:.3f}＝本公司 TTM 營收年增 {_GR['company_g']:.1%} ÷ 同業中位 {_GR['peer_median_g']:.1%}（{_GR['quarter']} 季同業 {_GR['n_peers']} 家），分子分母同為 TTM。前瞻版（共識 FY2027E 營收年增：本公司 ÷ 同業中位）＝", T0(Vv("rm_fg"), "0.000"),
                  "，前瞻 PSG 讀數 ", T0(Vv("rm_fpsg"), "0.000"), "，歷史 PSG 用過去四季成長、成長比用前瞻，口徑不一致，只留紀錄。同業名單在看結果前定好：電商平台（Amazon、MercadoLibre、Sea）、商家支付（PayPal、Block）；Wix、BigCommerce、GoDaddy、Etsy、eBay、Adyen、Global-E、Toast 不在本批收盤檔（缺），Stripe 未上市。"))
put(RD, "A42", FX("DCF（股票薪酬加回）對照：每股價值 ", T0(f"Recon!C{SB['shv']}", "0.00"), " 美元（情境 B），目標價 ", T0(f"Recon!B{RCR['sbc_tp']}", "0.00"), " 美元（情境加權），標準 DCF ", T0(Vv("tpdcf"), "0.00"),
                  " 美元；股份薪酬近四季占營收 ", T0(I("sbc_pct"), "0.00%"), "（Derived；低於 15%，G13 延伸期收斂不適用），主模型已計為費用，加回讀數只作對照。"))
put(RD, "A43", FX("股數（DCF 規格第 3a 節）：基準＝2026-09-30 流通股（Class A＋B）", T0(I("sh_out"), "#,##0.0"), " 百萬＋選擇權 ", T0(I("opt_n"), "#,##0.0"), " 百萬（加權履約價 ", T0(I("opt_k"), "0.00"), " 美元）以現價做庫藏股法＋RSU ", T0(I("rsu_n"), "0.00"), "＝",
                  T0(I("sh_val"), "#,##0.0"), " 百萬股（Derived）；Sens 低案＝流通股、高案＝全部選擇權與 RSU。現金、投資與股數同為 2026-09-30；2026 年第四季的買回不預測。"))
put(RD, "A44", "G6 口徑一致：歷史 PS 與 PSG 相對值已含利潤率差；Comparable 主腿為同業中位 P/S（" + PXD + " 現價口徑）乘相對倍數乘目標日 TTM 營收，除以基本流通股（不加淨現金、Shopify 無非控制權益）。股數口徑：所有 P/S 倍數（本公司現行、同業、歷史相對倍數庫）一律用基本流通股（市值＝價格 x 流通股），Comparable 的每股價值因此除以基本流通股，DCF 的每股價值除以稀釋股數（庫藏股法）；WACC 權重與反向 DCF 的現價股權價值亦用稀釋股數。")
put(RD, "A45", FX("G7 同業 P/S：中位數取 " + PXD + " 現價口徑 ", T0(Vv("ps_med"), "0.00"), "（資料庫最近一季中位 ", "%.2f" % PSP["db_last_quarter"]["median"], "）；資料日早於現價日者標逾期（",
                  e(f'COUNTIF(Val!E{VR["peers"][list(PSP["peers"])[0]]}:E{VR["peer_end"]},"逾期*")'), " 家）。Sea、MercadoLibre 報表以美元列示。"))
put(RD, "A46", "無風險利率（G11 第 5 條）：現金流為美元，" + ("取現價同日美國財政部 10 年期（Advisor Perspectives 轉載；共用檔 market_params_" + FN.PX.DATE + ".json 的 US 值取值日 2026-12-02 已逾期，本模型不用）＝" if FN.RF_LOCAL else "讀 software_ai/data/market_params_" + FN.PX.DATE + ".json 的 US＝") + f"{RF['value']:.2%}（{RF['date']}，{RF['tag']}）；ERP 5%，β＝StockAnalysis 5 年 {sg('beta_ss')[1]} 與 Yahoo Finance 5 年 {sg('beta_yh')[1]} 各自 Blume 調整後平均（區間 ∓0.30）。")
put(RD, "A47", "給 AI供應鏈 的待登錄事項：Shopify 的 AI 需求端證據（均為公司說法，Interested-party）：AI 帶來的訂單為一年前 3.3 倍（Q3'26）、共同制定 Google Universal Commerce Protocol、Agentic Storefronts 把商品目錄接到 ChatGPT、Gemini、Copilot、Perplexity；內嵌 Sidekick 助手。Shopify 不自建 AI 算力，推論向雲端與模型商購買。")
put(RD, "A48", "未找到／未查（缺哪個數字）：代理式購物 GMV 金額與占比；代理業者分潤或費率；Shopify Payments 營收；活躍商家數；內嵌 AI 推論成本；Q4'26 稀釋股數；FY2028 共識；第二個股價來源。")
put(RD, "A49", "量測到的事實（Verified，逐列見 Q、Seg、Hist 頁與 facts_shopify.csv）：季度與年度 US GAAP 科目、分部營收與營收成本、GMV、MRR、Payments 滲透率、放款與商家預支款餘額、資產負債表、股數與選擇權；Interested-party：公司指引、AI 訂單倍數與經濟條件說法、共識與媒體轉述；"
              "Derived：抽成率、訂閱換算係數、營業費用率、β（Blume）、相對倍數；Assumed（區間見 In 頁）：基準 GMV 年增、抽成率路徑、MRR 年增、代理式購物三個量、成本率、營業費用率、稅率、ERP、永續成長率、情境權重。")
put(RD, "A50", "DCF 標準規格 v1.1.4 套用：(1) NOPAT＝EBIT − MAX(0, EBIT) x 稅率；(2) Val 頁『終值假設是否自洽』檢查列；(3) 第 3a 節：現金、有價證券與長期投資計入，股權投資依 inv_k 計入，無有息債務，選擇權庫藏股法；Shopify 無非控制權益。")
if DIR_UNDET:
    put(RD, "A51", DIR_BANNER)
_SC = list((SENS or {}).get("cases", {}).items())
_NG = [(k, v) for k, v in _SC if isinstance(v.get("gate"), (int, float)) and v["gate"] < 0]
put(RD, "A52", FX("失效條件（可觀察）：收支關卡（FY2026–FY2030 FCFF − 稅後利息 − 股利，情境 B ", T0(Vv("gate_B"), "#,##0"), " 百萬美元）", e(Vv("gate_chk")), "；敏感度 ", str(len(_SC)), " 案中收支關卡不通過 ", str(len(_NG)), " 案。",
                  "估值評等（", e(Vv("val_rating")), "）的推翻條件見重判觸發點與 Recon 頁反解。"))
put(RD, "A53", "待判斷（交專案負責人）：(1) Shopify Capital 放款增量是否扣入 FCFF（本版扣；公司自由現金流不扣，Sens 列 loan_in）；(2) 同業名單是否加入 Wix、GoDaddy、Etsy、eBay、Adyen、Global-E（需補收盤檔）；(3) 股權投資計入比例（本版 100%）。")
for rr_ in list(range(1, 18)) + [29, 30, 31, 41, 42, 43, 44, 45, 46, 47, 48, 49, 50, 51, 52, 53]:
    RD[f"A{rr_}"].alignment = Alignment(wrap_text=True, vertical="top")
RD.column_dimensions["A"].width = 120
RD.column_dimensions["B"].width = 36; RD.column_dimensions["C"].width = 36; RD.column_dimensions["D"].width = 36

SO = S["Sources"]
put(SO, "A1", "Sources — 來源與版本", BOLD)
for i_, (a, b_) in enumerate([("事實總帳", "facts_shopify.py → data/facts_shopify.csv、data/research_shopify.md"),
                              ("官方資料", "Shopify 季度新聞稿（SEC EDGAR 8-K 附件 99.1，Q4'24–Q3'26）、10-Q（Q3'26）、10-K（FY2025）、SEC XBRL companyfacts；URL 見 facts_shopify.csv 出處欄"),
                              ("現價", f"{FN.PXFILE}（SHOP 與同業 AMZN、MELI、SE、PYPL、XYZ；每週換價）"),
                              ("利率與 β", f"software_ai/data/market_params_{FN.PX.DATE}.json（US）、StockAnalysis 統計頁、Yahoo Finance"), ("同業與歷史倍數", f"StockAnalysis ratios 頁（data/relmult_hist/raw/SHOP.txt、peer_ps.d/{FN.PX.DATE}/shopify.csv、out/shopify.json）"),
                              ("代理式購物與市場反應", "Shopify Q3'26 新聞稿與法說（AI 訂單倍數）、PPC Land 等媒體轉述；StockAnalysis 預估頁 2026-12-21")]):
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
