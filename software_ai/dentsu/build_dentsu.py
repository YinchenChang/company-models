#!/usr/bin/env python3
"""電通集團（Dentsu Group，4324.T）個股模型 v0.2（原型 L＋A：按人力計價的服務淨營收＋日本媒體量佣金；四個報告分部〔日本、Americas、EMEA、APAC〕→ 損益表 → FCFF DCF＋P/S Comparable）。
用法：python3 build_dentsu.py <raw.xlsx> [--sens data/sens_v02_20261224.json] [--rowmap rowmap.json] [--rev data/rev_solve_v02.json] [--set key=value ...]
所有計算為活公式；輸入在 In 頁（藍字），寫死的輸入值由 data/inputs/in.csv 擁有。LibreOffice 重算後才有快取值。本版未做事前驗證。
樣板：software_ai/publicis（同次產業，淨營收口徑、四條業務線）；季報（前三季實績＋第四季估計）處理參照 software_ai/omnicom；日圓與日本 rf 參照 software_ai/cyberagent。
"""
import datetime, hashlib, importlib.util, json, os, sys
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1]
def arg(name): return sys.argv[sys.argv.index(name) + 1] if name in sys.argv else None
SENS, ROWMAP, REVS = arg("--sens"), arg("--rowmap"), arg("--rev")
SETS = {}
for i, a in enumerate(sys.argv):
    if a == "--set":
        k, v = sys.argv[i + 1].split("=", 1); SETS[k] = float(v)
VER, VDATE = "0.2", os.environ.get("VDATE", "20261224")
SLUG = "dentsu"
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC, RFC, FXC = PX.close("DENTSU"), PX.rf("JP"), PX.fx("USDJPY")
PXD = datetime.date.fromisoformat(PXC["date"])
PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_%s.json" % (PX.DATE, SLUG)
PP = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
PPC = PP["companies"][SLUG]["groups"]["all"]
RM = json.load(open(os.path.join(DATA, "relmult_hist", "out", SLUG + ".json"), encoding="utf-8"))
RM_VP = RM.get("valid_points") or {}
# v0.2：有效點只有 10（同業三家只出半年報），規格的退路值是 1.00；但 10 點已涵蓋滿 5 年，且退路值高於 2022 年底以來的每一點，故改用本公司自己的 PS 讀數（Derived），退路值列對照案。偏離規格，README 明講。
RM_PSR0 = RM["ps_reading"]
RM_OK = bool(RM_VP.get("meets_12")) and RM.get("geo_base") is not None
RM_BASE = RM["geo_base"] if RM_OK else round(RM_PSR0, 4)
RM_PTS = [(p["q"], p["rel"]) for p in RM["groups"]["all"]["ps_series"] if p.get("rel") is not None]
RM_PSR = RM.get("ps_reading")
RM_LO = round(min(v for q, v in RM_PTS), 4)   # 敏感度區間＝實測序列最低／最高（退路值不是推導值）
RM_HI = round(max(v for q, v in RM_PTS), 4)
RM_METHOD = (RM.get("method_version") or "v2").split("（")[0]
OWN_PS = PP["companies"][SLUG]["own_ps"]
# 本公司現行 P/S 與 Comparable 腿同口徑：同業與本公司市值都不含非控制權益、營收都是合併口徑，相除已只剩母公司股東價值，不可再扣一次
OWN_REL = OWN_PS / PPC["peer_median_ps"]
RM_TXT = ("序列已建立（%s～%s），PS 有效點 %d < 12（PUB、WPP_L、HAVAS 只有半年資料，Q1／Q3 同業中位不足 2 家）、PSG %d 點；規格的退路值為 1.00，本模型改用自己的歷史讀數："
          "%.2f（10 個半年點中位，涵蓋滿 5 年；序列 %.2f–%.2f）；現行 P/S 相對值 %.2f。2022 年底以來沒有一點超過 0.86，退路值 1.00 等於假設追平同業，沒有依據，只列 Sens 對照案" % (
              RM["window"]["first"], RM["window"]["last"], RM_VP.get("ps", 0), RM_VP.get("psg", 0), RM_PSR or float("nan"), RM_LO, RM_HI, OWN_REL))
PXS = PXD.isoformat()
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json"), encoding="utf-8"))
TKI = TK["items"]


def task_cost(tier):  # 每成功任務推論成本（Task 5：長程代理，人類 8 小時）＝每次嘗試成本 ÷ 成功率；美元
    g = lambda n: TKI[n]["values"]
    f, c, d = (g(k)[4] for k in ("IF_TaskTokFresh", "IF_TaskTokCached", "IF_TaskTokDec"))
    return (f * g(f"IF_PriceFresh_{tier}") + c * g(f"IF_PriceCached_{tier}") + d * g(f"IF_PriceOut_{tier}")) / 1e6 / g(f"IF_TaskSucc_{tier}")[4]


CPS = {t: task_cost(t) for t in ("Terra", "Sol", "Astra")}
TLEN = TKI["IF_TaskLen"]["values"][4]
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
wb = openpyxl.Workbook()
SH = {n: wb.active if n == "README" else wb.create_sheet(n) for n in ["README", "In", "Q", "Seg", "PL", "DCF", "Val", "RevDCF", "Recon", "Sens", "Sources"]}
SH["README"].title = "README"

D0 = "Verified"; IP = "Interested-party"; AN = "Analogy"; AS = "Assumed"; DE = "Derived"
FY25 = "電通集團 FY2025 決算相關公告（2026-02-13）https://www.group.dentsu.com/en/news/release/pdf-cms/2026004-0213en.pdf（FY2025 預測與實績差異表）"
IRP = "電通集團 Integrated Report 2026（2026-08-31）https://www.group.dentsu.com/en/sustainability/common/pdf/integrated-report2026.pdf（FY2025／FY2024 分部淨營收、利益率、有機成長）"
H1R = "電通集團 2026 半期報告書英文版（2026-06-30 止）https://www.group.dentsu.com/en/ir/common/pdf/2026_semiannual.pdf"
Q3B = "電通集團 FY2026 第三季決算（2026-11-16）經 BigGo Finance 轉載 https://finance.biggo.com/news/JP_4324.T_2026-11-16（只用於說明會內容；財報數字改取決算短信原檔）"
Q3T = "電通集團 2026 年 12 月期第三季決算短信（2026-11-16，TDnet 原檔）"
TSN = "電通集團 2025 年 12 月期決算短信（2026-02-13）https://www2.jpx.co.jp/disc/43240/140120260108531049.pdf"
YSR = "電通集團 FY2025 有價證券報告書（第 177 期）"
Q3M = "medianews4u 2026-11-17（電通 Q3 FY2026 報導）https://www.medianews4u.com/dentsu-reports-3-7-organic-revenue-decline-in-q3-fy2026-india-supports-apac-growth-recovery/"
Q3MP = "MediaPost 2026-11-17 https://www.mediapost.com/publications/article/419465/dentsu-downgrades-outlook-after-q3-revenue-shortfa.html"
SAQ = "StockAnalysis 季度報表 https://stockanalysis.com/quote/tyo/4324/financials/?period=quarterly（損益）、/balance-sheet/?period=quarterly、/cash-flow-statement/?period=quarterly（2026-12-21 擷取；轉載公司 IFRS 報表）"
MTMP = "電通集團中期經營計畫更新（2026-09-17）https://www.group.dentsu.com/en/ir/common/pdf/MTMP2026E.pdf"
RST = "電通集團國際事業重組進度（2026-02-13）https://www.group.dentsu.com/en/news/release/pdf-cms/2026003-0213en.pdf"
DIVR = "電通集團 FY2025 與 FY2026 股利公告（2026-02-13）https://www.group.dentsu.com/en/news/release/pdf-cms/2026005-0213en.pdf"
SAF = "StockAnalysis 預測頁 https://stockanalysis.com/quote/tyo/4324/forecast/（S&P Global 共識；頁面更新 2026-09-11，Q3 決算前）"
RES = "software_ai/dentsu/data/research_dentsu.md、facts_dentsu.csv"
INP = []

import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    if tag == IP and not inc: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------- 市場與資本結構
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s（Yahoo Finance 日線收盤，未還原股利；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 收盤）" % PXS, "JPY/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 DENTSU（4324.T，東證；Yahoo Finance 日線收盤；單一來源；與 markets/invest_map/data/closes_extra_20261221_b2.csv 的 4324.T 2026-12-18 收盤 3,367 相同）" % PXF)
add("bs_date", "資產負債表日（2026 第三季底）", "日期", None, datetime.date(2026, 9, 30), None, D0, Q3T + "（資產負債表 2026-09-30）")
add("sh_basic", "普通股流通股數（扣庫藏股與信託持有的股份）", "M股", None, 259.586, None, D0, H1R + "：2026 上半年基本加權平均股數 259,586 千股；2026-09-30 期末發行 265,800,000 − 自己股 6,214,224＝259,585,776 股（" + Q3T + "）；第二來源 StockAnalysis 統計頁與 GuruFocus 流通股 259.59M（發行 265.8M − 庫藏 5.3132M，差額為信託持有的股份）")
add("sh_dil", "稀釋股（股票報酬計畫；上半年稀釋平均 − 基本平均）", "M股", None, 1.018, None, DE, H1R + "：稀釋加權平均 260,604 千股 − 基本 259,586 千股")
add("cash", "現金及約當現金（2026-09-30）", "JPY M", None, 293252.0, None, D0, SAQ + "：Cash & Equivalents 293,252（2026-06-30 為 366,363，與 " + H1R + " 相同；2025-12-31 為 295,183）")
add("debt", "公司債與借款（2026-09-30；不含租賃負債）", "JPY M", None, 461123.0, None, D0, SAQ + "：流動 164,902＋非流動 296,221（2026-06-30 公司債與借款 108,942＋341,212＝450,154，與 " + H1R + " 相同）；租賃負債（2025-12-31 約 190,906）不列債務，因 FCFF 已扣租賃付款（見 lease_pct）；退休福利負債 16,180（6-30）未列（小）")
add("nci", "非控制權益（2026-09-30；帳面；只作對照）", "JPY M", None, 59862.0, None, D0, SAQ + "：Minority Interest 59,862（6-30 為 61,119）；主要為電通綜研（Dentsu Soken）少數股東；ITOCHU 公開收購後電通綜研仍為子公司（公司 2026-08-31 公告）；非控制權益占淨利約 11%，帳面明顯低於其分得的價值，估值改按 nci_pct 比例扣除")
add("assoc_bs", "權益法投資帳面值（2026-09-30）", "JPY M", None, 62797.0, None, D0, Q3T + "資產負債表：以權益法處理之投資 62,797（2026-06-30 為 69,557，2025-12-31 為 53,164）；權益法損益不在 FCFF 內，故以帳面值加入估值橋")
add("oncfa", "其他非流動金融資產（2026-09-30；不計入估值橋，只作對照）", "JPY M", None, 110393.0, None, D0, Q3T + "資產負債表：其他金融資產（非流動）110,393（2025-12-31 為 107,661）；" + YSR + "：2025-12-31 其他金融資產合計 129,950（流動＋非流動），其中股票 64,192（上市 40,587、未上市 23,605），其餘為押金、債權等；多屬業務往來持股，變現時點與稅負不明，不計入淨現金；計入的影響列在 Val 頁對照列")
add("dps", "持有期間股利（股價基準日起 12 個月；FY2026 期末股利預估 0）", "JPY/股", None, 0.0, None, IP, DIVR + "：FY2025 年度股利 0 圓、FY2026 預估 0 圓（中期、期末、全年）；FY2027 中期股利未公告，基準 0", "公司預估")
add("rf_date", "無風險利率基準日", "日期", None, datetime.date(2026, 12, 18), None, D0, "本模型自填（共用 market_params_%s.json 的 JP 值日期為 %s，早於現價日 13 個交易日，依工作單只寫進本模型）" % (PX.DATE, RFC["date"]))
add("rf", "無風險利率（日本 10 年期公債，2026-12-18）", "比例", 0.022, 0.0270, 0.032, IP,
    "Trading Economics 日本 10 年期公債頁 https://tradingeconomics.com/japan/government-bond-yield（2026-12-21 擷取：「rose to 2.71%% on December 21, 2026」，前一交易日 2.70%%）；第二來源日本財務省 jgbcme.csv 2026-12-17＝2.701（12-18 尚未收錄）；共用檔 px.rf(\"JP\") 為 %s 的 %.3f%%" % (RFC["date"], RFC["value"] * 100), "非官方收盤、單一來源（官方值只到前一日）")
add("beta_raw", "本公司實測 Beta 原始值（兩來源平均；v0.2 起只供對照，不進基準）", "—", None, 0.2429, None, DE,
    "StockAnalysis 統計頁 Beta (5Y) 0.35（https://stockanalysis.com/quote/tyo/4324/statistics/，頁面更新 2026-09-24）；GuruFocus 摘要頁 Beta 0.1357（https://www.gurufocus.com/stock/TSE:4324/summary，2026-12-18 價格頁）；DCF 規格第 2 節：兩來源 Blume 調整後取中位數＝0.67×(0.35＋0.1357)/2＋0.33＝0.49；低＝較低來源、高＝1.0（市場；涵蓋同業 OMC 0.69、PUB 0.64）")
add("beta_peer", "同業 β 原始中位（不去槓桿；只用於 Sens 對照案）", "—", None, 0.715, None, DE,
    "四家同業 Beta 原始值中位（與 Comparable 同業組相同）：Omnicom 0.69（software_ai/omnicom In 頁 beta_raw；Fox Business，第二來源 StockAnalysis 0.70）、Publicis 0.64（StockAnalysis 統計頁 Beta (5Y)，2026-11-08）、WPP 0.74（https://stockanalysis.com/quote/lon/WPP/statistics/ Beta (5Y)，頁面更新 2026-11-07）、Havas 1.03（https://stockanalysis.com/quote/ams/HAVAS/statistics/ Beta (5Y)，頁面更新 2026-12-19；Havas 2024-12 自 Vivendi 分拆上市，未滿 5 年，5 年 β 實際涵蓋約 2 年）；中位＝(0.69＋0.74)/2＝0.715，Blume 後 0.809")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前債務信用利差（相對 rf）", "比例", 0.004, 0.008, 0.015, AS, "2026 前三季利息費用約 20,464（StockAnalysis 季度 6,450＋7,122＋6,892，含租賃利息）÷（借款約 455,000＋租賃約 190,000）＝約 3.2%，約 rf＋0.5 點；A 級國內發行體；基準 0.8 點")
add("g_tv", "永續成長率", "比例", 0.0, 0.01, 0.02, AS, "DCF 標準規格預設 3%（2–4%）；日圓模型（CyberAgent、Recruit）用 2%；本模型再減 1 點：情境 B 的 AI 淨效果到 FY2032 仍每年擴大約 1.5% 淨營收（Seg 頁），終值若照 2% 成長等於假設侵蝕在 FY2032 停止，與命題（侵蝕）不一致；基準 1%（偏離標準，見 README 決策紀錄）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC（新投資價值中性）")
add("tax", "稅率（NOPAT 與損益）", "比例", 0.30, 0.33, 0.37, AS, "2026 前三季所得稅 33,632 ÷ 稅前利益 93,364＝36.0%（決算短信，Derived；含海外虧損不可抵稅）；日本法定約 30.6%；基準 33%")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
add("cm_adj", "Comparable 倍數調整係數（本公司對同業中位數的歷史相對倍數；rel_mult 基準）", "倍", RM_LO, RM_BASE, RM_HI, DE,
    "software_ai/data/relmult_hist/out/dentsu.json（產生日 %s；方法 %s）：%s；低／高＝序列實測最低／最高；同業 OMC、PUB、WPP_L、HAVAS（companies.d/dentsu.json）" % (RM.get("generated", "—"), RM_METHOD, RM_TXT))
add("ps_use_db", "同業 P/S 來源切換（0＝現價日同業 P/S；1＝資料庫最近一季中位；Sens 對照案）", "旗標", None, 0, None, AS, "G7 第 2 條：Sens 對照案，基準 0")
add("ps_med_db", "同業 P/S：資料庫最近一季中位（對照用）", "倍", None, PPC["db_last_quarter"]["median"], None, DE, PPF + " db_last_quarter（季末 %s，%d 家；Derived）" % (PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["n_peers"]))
add("sbc_pct", "股票薪酬占營收（只用於「股票薪酬加回」DCF 對照讀數）", "比例", 0.001, 0.0011, 0.002, DE, "FY2025 有價證券報告書：股份基礎給付費用 1,532 ÷ 營收 1,435,245＝0.11%（FY2024 1,370，0.10%）；低於 15%，G13 延伸期收斂不適用")
# ---------------- FY2026 基期（前三季實績＋第四季估計）
add("m9_nr", "2026 前三季淨營收（net revenue，公司稱 gross profit）", "JPY M", None, 867156.0, None, D0, Q3T + "：gross profit ¥867.156bn（+1.9%）；StockAnalysis 季度 295,065＋288,003＋284,088＝867,156 相同")
add("m9_rev", "2026 前三季營收", "JPY M", None, 1067597.0, None, D0, Q3T + "：Revenue ¥1.067597tn（+5.3%）；StockAnalysis 季度 357,129＋360,223＋350,245 相同")
add("m9_nr25", "2025 前三季淨營收", "JPY M", None, 851332.0, None, D0, Q3T + "損益表：851,332")
add("m9_opu", "2026 前三季調整後營業利益（underlying operating profit）", "JPY M", None, 101932.0, None, D0, Q3T + "：¥101.932bn（−8.1%），利益率 11.8%" + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("m9_opu25", "2025 前三季調整後營業利益", "JPY M", None, 110975.0, None, D0, Q3T + "：110,975（2026 前三季 101,932，年減 8.1%）（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("m9_op", "2026 前三季營業利益（IFRS）", "JPY M", None, 103578.0, None, D0, Q3T + "：statutory operating profit ¥103.578bn（含第一季出售電通銀座大樓與 CARTA 股份的利益）")
add("m9_ebt", "2026 前三季稅前利益", "JPY M", None, 93364.0, None, D0, Q3T + "損益表：93,364")
add("m9_tax", "2026 前三季所得稅", "JPY M", None, 33632.0, None, D0, Q3T + "損益表：33,632")
add("m9_ni", "2026 前三季歸屬母公司淨利", "JPY M", None, 53040.0, None, D0, Q3T + "：¥53.04bn；StockAnalysis 季度 40,153＋6,124＋6,763 相同")
add("m9_nci", "2026 前三季非控制權益損益", "JPY M", None, 6691.0, None, D0, Q3T + "損益表：6,691")
add("h1_gain", "2026 上半年一次性利得（固定資產出售利益＋其他收益；調整後營業利益中扣除）", "JPY M", None, 36771.0, None, D0, H1R + "：gain on sale and retirement of non-current assets 29,634（主要為電通銀座大樓）＋other income 7,137")
add("am_h1", "2026 上半年收購無形資產攤銷", "JPY M", None, 12268.0, None, D0, H1R + "：調整後營業利益調節表 amortization of acquisition intangibles 12,268")
add("m9_jp", "2026 前三季淨營收：日本", "JPY M", None, 347676.0, None, D0, Q3T + "：¥347.676bn（報告 −2.7%，有機 +2.5%；CARTA 出表）")
add("m9_am", "2026 前三季淨營收：Americas", "JPY M", None, 233687.0, None, D0, Q3T + "：¥233.687bn（報告 +1.4%，有機 −5.5%）")
add("m9_em", "2026 前三季淨營收：EMEA", "JPY M", None, 204627.0, None, D0, Q3T + "：¥204.627bn（報告 +8.7%，有機 −2.6%）")
add("m9_ap", "2026 前三季淨營收：APAC（不含日本）", "JPY M", None, 76280.0, None, D0, Q3T + "：¥76.28bn（報告 +8.5%，有機 +0.7%）；" + Q3M + "：76.3bn")
add("y9_jp", "日本 前三季淨營收報告年增", "比例", None, -0.02740627, None, DE, Q3T + "分部資訊：2026 年 347,676 ÷ 2025 年 357,473 − 1")
add("y9_am", "Americas 前三季淨營收報告年增", "比例", None, 0.01358461, None, DE, Q3T + "分部資訊：2026 年 233,687 ÷ 2025 年 230,555 − 1")
add("y9_em", "EMEA 前三季淨營收報告年增", "比例", None, 0.08677087, None, DE, Q3T + "分部資訊：2026 年 204,627 ÷ 2025 年 188,289 − 1")
add("y9_ap", "APAC 前三季淨營收報告年增", "比例", None, 0.08463201, None, DE, Q3T + "分部資訊：2026 年 76,280 ÷ 2025 年 70,328 − 1")
add("o9_jp", "2026 前三季調整後營業利益：日本", "JPY M", None, 82192.0, None, D0, Q3T + "：¥82.192bn（利益率 23.6%）" + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("o9_am", "2026 前三季調整後營業利益：Americas", "JPY M", None, 45710.0, None, D0, Q3T + "：¥45.71bn（19.6%）" + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("o9_em", "2026 前三季調整後營業利益：EMEA", "JPY M", None, 18339.0, None, D0, Q3T + "：¥18.339bn（9.0%）" + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("o9_ap", "2026 前三季調整後營業利益：APAC", "JPY M", None, -1924.0, None, D0, Q3T + "：−¥1.924bn（−2.5%）；" + Q3M + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("f25_jp", "FY2025 淨營收：日本", "JPY M", None, 495600.0, None, D0, IRP + "：495.6bn（十億位）")
add("f25_am", "FY2025 淨營收：Americas", "JPY M", None, 315700.0, None, D0, IRP + "：315.7bn（頁面標示不一，依文字利益率 22.5%→22.9% 判讀）")
add("f25_em", "FY2025 淨營收：EMEA", "JPY M", None, 271900.0, None, D0, IRP + "：271.9bn")
add("f25_ap", "FY2025 淨營收：APAC", "JPY M", None, 107300.0, None, D0, IRP + "：107.3bn")
add("m25_jp", "FY2025 調整後營業利益率：日本", "比例", None, 0.244, None, D0, IRP + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("m25_am", "FY2025 調整後營業利益率：Americas", "比例", None, 0.229, None, D0, IRP + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("m25_em", "FY2025 調整後營業利益率：EMEA", "比例", None, 0.124, None, D0, IRP + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("m25_ap", "FY2025 調整後營業利益率：APAC", "比例", None, 0.025, None, D0, IRP + "（公司揭露實績；公司自訂調整口徑，非 IFRS）")
add("g4_jp", "2026 第四季日本淨營收相對 2025 第四季的報告成長", "比例", -0.04, 0.01, 0.04, AS, "全年有機指引「略高於 3%」（Q3 由 2–3% 上修，Interested-party）隱含第四季有機約 +4～5%；但第三季有機 −2.4%（首次轉負），CARTA 出表使報告成長比有機低約 5 點（前三季報告 −2.7% 對有機 +2.5%）；基準 +1%")
add("g4_am", "2026 第四季 Americas 淨營收報告成長（日圓）", "比例", -0.03, 0.03, 0.07, AS, "全年有機指引下修到 −5%～−6%、第三季有機 −6.5%（" + Q3MP + "）；日圓兌美元 2026-12-18 為 161.5，較一年前貶值約 6%（換算順風）；基準 +3%")
add("g4_em", "2026 第四季 EMEA 淨營收報告成長（日圓）", "比例", 0.02, 0.07, 0.11, AS, "全年有機指引下修到約 −2%、第三季 −7.1%；前三季報告 +8.7% 對有機 −2.6%（歐元兌日圓換算約 +11 點）；基準 +7%")
add("g4_ap", "2026 第四季 APAC 淨營收報告成長（日圓）", "比例", 0.0, 0.06, 0.10, AS, "全年有機指引約 +1%；第三季 +10.3%（一次性因素）、前三季報告 +8.5%；基準 +6%")
add("om_q4d", "2026 第四季各分部調整後營業利益率相對（FY2025 分部利益率＋第四季季節性加碼）的變動", "比例", -0.03, -0.01, 0.005, AS, "第三季集團利益率 10.5%，年減 4.5 點（" + Q3M + "）；公司維持全年調整後營業利益 166.3bn（隱含第四季約 64.4bn、17.7%，Interested-party）；基準 −1 點")
add("gd_nr", "FY2026 淨營收指引", "JPY M", None, 1230200.0, None, IP, Q3T + "：gross profit ¥1.2302tn（+2.7%）", "公司指引")
add("gd_opu", "FY2026 調整後營業利益指引", "JPY M", None, 166300.0, None, IP, Q3T + "：¥166.3bn（−3.6%，維持）；利益率 13% 區間", "公司指引")
add("gd_org", "FY2026 有機成長指引", "比例", None, -0.01, None, IP, Q3B + "、" + Q3MP + "：約 −1%（由 0～+1% 下修）", "公司指引")
add("hc26", "員工數（約，2025-12-31）", "千人", None, 72.4, None, IP, IRP + "：約 67,000 人＋全公司職能約 5,400 人；國際事業 2026 年再減約 1,300 人（3,400 人計畫第三季已完成，" + Q3B + "）", "公司自揭約數")
# ---------------- 命題（原型 L＋A）
add("hrs", "每人年可計費工時", "小時/年", 1400, 1600, 1800, AS, "公司不揭露；廣告代理業無利用率揭露，取與 Publicis、Omnicom 相同的值；只影響每工時淨營收與代理任務數（推論成本），不影響營收")
add("hg", "AI 前員工數成長（任務數與所需人力換算用）", "比例/年", -0.02, 0.0, 0.01, AS, "國際事業 2025–2026 減約 3,400 人（約 8%）、2026 年再刪 70–80 個法人（中期計畫，Interested-party）；基準 0")
add("g_jp", "AI 前日本淨營收成長（FY2027 起）", "比例/年", 0.0, 0.02, 0.035, AS, "日本有機 FY2024 +4.0%、FY2025 +6.2%（" + IRP + "，Interested-party）、FY2026 指引略高於 3%；但 2026 第三季 −2.4%（首次負成長）；日本廣告市場名目約 1–3%；基準 2%")
add("g_am27", "AI 前 Americas 淨營收成長 FY2027（大客戶流失延續）", "比例", -0.082, -0.036, 0.0, AS, "FY2025 有機 −3.0%、FY2026 指引 −5%～−6%；執行長稱大客戶流失影響延續到下一年度（" + Q3B + "）；2025 年底商譽減損測試假設翌期起 5 年成長 −8.2%～1.5%（" + TSN + "，只揭露範圍、沒有逐年）；基準 −3.6% 介於範圍之間，是本模型的判斷（前一版寫成公司 FY2027 的假設，查無此揭露，更正）；低＝公司範圍下緣")
add("g_am", "AI 前 Americas 淨營收成長（FY2028 起）", "比例/年", -0.02, 0.01, 0.03, AS, "第三季 CXM 有機 +0.8%（2022 年以來首次轉正）、媒體 −6.6%；中期計畫目標有機 2–3%（FY2028，Interested-party）；減損測試永續成長 1.5%；基準 1%")
add("g_em", "AI 前 EMEA 淨營收成長（FY2027 起）", "比例/年", -0.02, 0.0, 0.02, AS, "FY2025 有機 −1.8%、FY2026 指引約 −2%、第三季 −7.1%、減損測試範圍 −2.0%～1.0%；義大利、德國能源成本為隱憂（" + Q3B + "）；基準 0")
add("g_ap", "AI 前 APAC 淨營收成長（FY2027 起）", "比例/年", -0.01, 0.02, 0.05, AS, "FY2025 有機 −6.8%、FY2026 指引約 +1%、第三季 +10.3%（一次性）；印度、波蘭等市場 >5%；公司稱多年衰退已見底（Interested-party）；基準 2%")
add("mi_d", "國際三分部調整後營業利益率的重組改善（FY2028 前累計；FY2027 一半）", "比例", 0.0, 0.015, 0.03, AS, "公司目標 FY2027 營業成本較 FY2025 初始預測減少 500 億圓以上（" + MTMP + "；FY2026 已實現約 420 億、" + RST + "）、FY2028 集團利益率 16%（Interested-party）；國際淨營收約 7,000 億圓，增量節省約 100 億圓＝約 1.4 點；基準 1.5 點，不假設達成 16%")
add("cen_cut", "總部與全公司職能費用削減比例（FY2028 前；FY2027 一半）", "比例", 0.0, 0.15, 0.3, AS, "中期計畫：全球總部費用 FY2028 較 FY2026 計畫減約 30%（" + MTMP + "，Interested-party）；第三季說明會：間接職能較 FY2026 預算減 20%、FY2027–28 再減 20%（約 120 億圓）；基準取目標一半")
add("salr", "人事成本占淨營收（AI 省工換算用）", "比例", 0.55, 0.62, 0.70, AS, "FY2025 員工給付費用合計 822,222（含裁員給付 15,646）÷ 淨營收 1,197,530＝68.7%，其中列在銷管費用者 751,793＝62.8%（有價證券報告書）；同業 Publicis 2026 上半年 65.6%（不含重組，Interested-party）；日本媒體佣金業務人力占比較低；基準 0.62，與銷管費用口徑相近")
add("k_jp", "日本的自動化強度（相對國際按工時計價業務的工時自動化比例）", "比例", 0.3, 0.5, 0.8, AS, "日本收入以電視等媒體買賣佣金與客戶業務為主（按媒體量計價），工時自動化的價格傳導較弱；第三季說明會稱部分作業工時減約 95%（個案，Interested-party）；無揭露；基準 0.5（同 Publicis Connected Media）")
add("a27", "AI 自動化工時占比 FY2027（國際三分部；相對 FY2026 基期的增量；情境共同）", "比例", 0.0, 0.02, 0.05, AS, "起點取 unit_economics L_a 區間下緣，與 Omnicom、Publicis 同")
add("n27", "AI 新服務營收占 AI 前國際淨營收 FY2027（情境共同）", "比例", 0.0, 0.01, 0.03, AS, "公司稱海外 SaaS 等 AI 收入有限（" + Q3B + "，Interested-party）；起點為假設")
add("d27", "客戶自製或改用平台 AI 工具流失的國際淨營收占比 FY2027（情境共同）", "比例", 0.0, 0.01, 0.03, AS, "Americas、EMEA 大客戶流失（媒體與創意；公司未揭露原因與金額）；同業 WPP 前三季淨營收 LFL −3.9%（Verified）為產業侵蝕訊號；起點為假設")
add("u27", "AI 對日本淨營收的淨效果 FY2027（AI 解決方案增量 − 平台自助投放分流；情境共同）", "比例", -0.01, 0.005, 0.02, AS, "公司稱日本 AI 相關銷售已反映在營收（" + Q3B + "，Interested-party），金額未揭露；起點為假設")
add("c_u", "日本 AI 增量的人事成本強度（相對人事成本率）", "比例", 0.3, 0.5, 1.0, AS, "AI 解決方案以平台與工具收費，人力需求低於按工時計價的服務；無揭露；基準 0.5（同 Publicis）")
add("mi_am", "Americas 調整後營業利益率的重組改善（FY2028 前累計；FY2027 一半；EMEA、APAC 另用 mi_d）", "比例", -0.035, 0.0, 0.015, AS,
    TSN + "：Americas 商譽減損測試（使用價值，翌期起 5 年）假設調整後營業利益率 16.6%～18.2%，低於 FY2025 實績 22.9% 與 2026 前三季 19.6%，公司自己沒有假設利益率回升；EMEA 同表 12.5%～13.5%，高於本模型，故 EMEA、APAC 仍用 mi_d。基準 0＝維持 FY2026 水準；低＝降到約 17.6%（公司區間內）；高＝與 mi_d 相同（原做法）。減損測試的利益率是否含總部費用分攤未揭露，所以不直接代入")
add("tlen", "代理任務長度（人類完成時間）", "小時", None, TLEN, None, D0, "Tokenomics v22.6 IF_TaskLen 第 5 項（8 小時；長程代理任務）；快照 data/tokenomics_snapshot_v22.6.json")
add("cps", "每成功任務推論成本（美元；Sol 層級市場價；Terra 為低、Astra 為高）", "US$/件", CPS["Terra"], CPS["Sol"], CPS["Astra"], AN,
    "Tokenomics v22.6：任務 5 每次嘗試 token × 層級有效牌價 ÷ 成功率（IF_TaskTok*、IF_Price*、IF_TaskSucc）；公司未揭露 token 量與代理任務量；廣告創意、媒體規劃與 CXM 任務以長程代理任務類比。高端＝只動成本一邊的上界")
add("px_dec", "每件推論成本逐年變動（FY2028 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準持平（保守）；低端每年降 25%")
add("cs", "自動化工時實際省下的人力成本比例（電通成本端；讓價給客戶另由價格保留率 r 處理）", "比例", 0.3, 0.6, 1.0, AS, "無揭露；0.6＝省下的人力一部分被再培訓、工具與資料成本吃掉；與 Omnicom、Publicis 同")
add("fxj", "美元兌日圓（推論成本換算）", "JPY/USD", None, FXC["rate"], None, D0, "software_ai/data/px/%s FX_USDJPY（%s 收盤）" % (PXF, FXC["date"]))
# ---------------- 成本、資本與現金流
add("dep_r", "折舊攤銷（不含收購無形資產；含使用權資產）占淨營收", "比例", 0.037, 0.041, 0.045, DE, H1R + "：2026 上半年折舊攤銷 36,283 − 收購無形資產攤銷 12,268＝24,015 ÷ 淨營收 583,068＝4.12%（2025 上半年 37,723）")
add("am_run", "FY2027 起每年收購無形資產攤銷", "JPY M", 18000, 24000, 28000, AS, "2026 上半年 12,268（Verified）× 2；FY2025 減損後無形資產減少，逐年遞減未建模")
add("rx_q4", "2026 第四季事業轉型費用與其他一次性費用", "JPY M", 2000, 8000, 15000, AS, "前三季隱含約 16,700（調整後與 IFRS 營業利益調節，Derived）；裁員計畫第三季已完成、年成本約 260 億圓（" + Q3B + "，Interested-party）")
add("rx27", "FY2027 事業轉型費用（重組）", "JPY M", 5000, 15000, 30000, AS, "中期計畫 FY2028 前再減 50–80 個國際法人、總部費用 −30%（" + MTMP + "）；FY2025 結構改革費用合計 33.0bn（" + RST + "）；基準 15,000")
add("rx_run", "FY2028 起每年事業轉型與一次性費用", "JPY M", 0, 10000, 20000, AS, "FY2025 結構改革費用 33.0bn（" + RST + "）、2026 上半年事業轉型費用 12,411（" + H1R + "）、FY2026 裁員年成本約 260 億圓（Interested-party）；國際整頓延續到 FY2028，視為常態成本，基準 10,000，進 NOPAT")
add("oth9", "2026 前三季財務收支與權益法淨額（稅前利益 − IFRS 營業利益）", "JPY M", None, -10214.0, None, DE, "m9_ebt 93,364 − m9_op 103,578（" + Q3T + "）")
add("q4_fin", "2026 第四季財務收支與權益法淨額", "JPY M", -6000, -3800, -2500, AS, "第三季 −3,804（稅前 15,905 − 營業利益 19,709，Derived）；上半年 −6,411；基準 −3,800")
add("oth_net", "FY2027 起財務收支與權益法淨額", "JPY M", -22000, -15000, -9000, AS, "2026 前三季年化 −13,600（Derived）；上半年財務費用 13,572、財務收益 3,792（Verified）；基準 −15,000")
add("nci_pct", "非控制權益占淨利比例（也用於估值：非控制權益分走的價值比例）", "比例", 0.09, 0.12, 0.15, DE, "2026 前三季 6,691 ÷（53,040＋6,691）＝11.2%（SAQ）；電通綜研利益占比上升；基準 12%")
add("capex_pct", "資本支出占淨營收", "比例", 0.02, 0.024, 0.028, DE, "2026 前三季 21,165 ÷ 867,156＝2.44%；FY2025 26,916 ÷ 1,197,530＝2.25%（StockAnalysis 季度現金流量表）")
add("lease_pct", "租賃付款（本金＋利息）占淨營收", "比例", 0.034, 0.037, 0.040, DE, YSR + "：FY2025 租賃債務償還（本金）37,040＋租賃債務利息費用 7,152＝44,192 ÷ 淨營收 1,197,530＝3.69%（另有短期與少額租賃 6,765 已在營業費用內；三者合計與揭露的租賃現金流出總額 50,958 相符）；2026 前三季本金 26,926 ÷ 867,156＝3.11%（前一版只計本金，漏了利息）；FCFF 扣租賃付款、租賃負債不列債務")
add("li_pct", "租賃付款中的利息比例（現金財務收支與終值用）", "比例", 0.14, 0.16, 0.18, DE, YSR + "：FY2025 租賃債務利息費用 7,152 ÷（本金 37,040＋利息 7,152）＝16.2%；FY2024 7,080 ÷（39,482＋7,080）＝15.2%")
add("wc_k", "營運資金增加占營收增量比例（負值＝流入）", "比例", -0.10, 0.0, 0.10, AS, "代理商應付媒體款大於應收；年度營運資金變動方向不穩（FY2024 全年 −114,899、FY2025 全年 −28,649、2026 前三季 −19,575，負值為流出；有價證券報告書、決算短信）；基準 0")
add("m9_wc", "2026 前三季營運資金流出", "JPY M", None, 19575.0, None, D0, Q3T + "現金流量表「營運資金增減額」−19,575：應收減少 244,907、存貨增加 12,359、其他流動資產增加 12,529、應付減少 210,597、其他流動負債減少 28,996（各項捨去尾數，加總差 1）")
add("wc_q4r", "前三季營運資金流出在第四季回流的比例（FY2026 FCFF 的季節性承重假設）", "比例", 0.5, 0.63, 1.0, DE, "公司口徑：2025 前三季流出 77,348、全年流出 28,649，即第四季流入 48,699（回流 63%；有價證券報告書、決算短信）；基準採公司自己的 2025 年實績（只有一年可算）；高＝全數回流（前一版假設）；資產負債表日用 9-30 現金，口徑一致")
add("m9_ocf", "2026 前三季營業現金流", "JPY M", None, 49250.0, None, D0, SAQ + "：−32,461＋127,576−45,865（上半年 95,115 與 " + H1R + " 相同）")
add("m9_capex", "2026 前三季資本支出", "JPY M", None, 21165.0, None, D0, SAQ + "：3,332＋5,201＋12,632（上半年 8,533 與 " + H1R + " 相同）")
add("m9_lease", "2026 前三季租賃付款（本金＋利息）", "JPY M", None, 32290.0, None, DE, Q3T + "現金流量表：租賃債務償還 26,926；利息季報未單列，以 FY2025 全年 7,152 × 3/4＝5,364 估計（" + YSR + "）；合計 32,290")
add("m9_acq", "2026 前三季併購現金（扣取得現金）", "JPY M", None, 109.0, None, D0, SAQ + "：−110＋0＋1")
add("acq_q4", "2026 第四季併購現金", "JPY M", 0, 0, 20000, AS, "前三季 109；中期計畫稱併購審慎選擇（Interested-party）；基準 0")
add("acq_run", "FY2027 起每年併購現金", "JPY M", 0, 0, 30000, AS, "預測只計有機成長、不計併購帶來的營收，併購支出基準為 0（價值中性）；高端為只扣支出、不計營收的保守案")
add("sh26", "FY2026 稀釋股數（上半年稀釋平均）", "M股", None, 260.604, None, D0, H1R + "：稀釋加權平均 260,604 千股（僅 EPS 顯示）")
add("bb", "FY2027 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.0, 0.01, AS, "2026 年無買回（前三季庫藏股取得 3 百萬圓）；可分配盈餘為負（" + DIVR + "）；基準 0")
add("dps_f", "FY2027 起每股股利（收支關卡用）", "JPY/股", 0.0, 50.0, 139.5, AS, "FY2024 139.5、FY2025 與 FY2026 0（" + DIVR + "）；公司稱致力早日恢復配息、未給時程；基準 50（約前次一半）")
add("cons_eps26", "賣方共識 FY2026 EPS（調整後口徑為主，與本模型 IFRS 稀釋 EPS 不可比；僅 Recon 對照）", "JPY/股", None, 321.29, None, IP, SAF + "：平均 321.29（241.10–375.10）；公司 FY2026 調整後基本 EPS 指引 328.21（" + Q3B + "）", "賣方預估；調整後口徑")
add("cons_tp", "賣方平均目標價（9 家；僅 Recon 對照）", "JPY/股", None, 3620.0, None, IP, SAF + "：平均 3,620、中位 3,600、低 3,000、高 4,000；共識評等 Hold（Q3 決算前）", "賣方預估")
# ---------------- β 與估值橋補列（v0.2；放在清單最後，不移動既有列）
add("beta_src", "β 做法（1＝四家同業去槓桿中位 → Blume → 依本公司負債比重新加槓桿；0＝本公司兩來源實測 Blume；2＝同業原始中位 Blume、不調槓桿）", "旗標", None, 1, None, AS,
    "docs/plan/自算產業β_20261105.md（先去槓桿、取同業中位、再 Blume、最後以本公司負債比加槓桿）；不用本公司實測的理由：對東證指數 R² 只有 0.04～0.11、對日經平均 0.00（トレーダーズ・ウェブ https://www.traders.co.jp/stocks/61_4324/technical ，2026-12-24：對東證 90 日 0.49、180 日 0.32；對日經 0.03、−0.07），資料商的兩個值也沒有寫明對哪個大盤；與阿里、美團、拼多多不用資料商低 β 的處理一致")
add("b_omc", "同業 β 原始值：Omnicom", "—", None, 0.69, None, DE, "software_ai/omnicom In 頁（Fox Business 0.69、StockAnalysis 0.70）")
add("de_omc", "同業負債 ÷ 市值：Omnicom", "倍", None, 0.419, None, DE, "債務 10,243.1 百萬美元（2026-09-30）÷ 市值 24,425（12-23 收盤）")
add("b_pub", "同業 β 原始值：Publicis", "—", None, 0.64, None, DE, "StockAnalysis 統計頁 Beta (5Y)，2026-11-08")
add("de_pub", "同業負債 ÷ 市值：Publicis", "倍", None, 0.126, None, DE, "金融負債 3,326 百萬歐元（2026-06-30）÷ 市值 26,303（12-23 收盤）")
add("b_wpp", "同業 β 原始值：WPP", "—", None, 0.74, None, DE, "https://stockanalysis.com/quote/lon/WPP/statistics/，2026-11-07")
add("de_wpp", "同業負債 ÷ 市值：WPP", "倍", None, 0.662, None, DE, "調整後淨負債 2,935 百萬英鎊（2026-06-30，https://www.wpp.com/en/news/2026-interim-results）÷ 市值 4,436；總債務未取得，用淨負債會使去槓桿 β 略偏高")
add("b_hav", "同業 β 原始值：Havas", "—", None, 1.03, None, DE, "https://stockanalysis.com/quote/ams/HAVAS/statistics/，2026-12-19；2024-12 上市，未滿 5 年")
add("de_hav", "同業負債 ÷ 市值：Havas", "倍", None, 0.21, None, DE, "金融負債 378 百萬歐元（2026-06-30，https://www.havas.com/wp-content/uploads/2026/07/havas-financial-report-half-year-2026.pdf）÷ 市值 1,801")
add("tx_peer", "同業稅率（去槓桿用）", "比例", None, 0.26, None, AS, "Omnicom 25.5%、Publicis 25.9%；Havas 2026 上半年 30.6%；單一值近似，影響不到 0.01")
add("wacc_adj", "WACC 平移（敏感度 ±1 個百分點；DCF 規格第 4 節）", "比例", -0.01, 0.0, 0.01, AS, "DCF 規格第 4 節：敏感度至少涵蓋 WACC ±1pt；基準 0。方向參考：公司 2025 年底商譽減損測試的稅前折現率 Americas 10.3%、EMEA 10.7%（" + TSN + "），約當稅後 8.1%～8.3%，高於本模型")
add("beta_adj", "β 平移（Blume 後、加槓桿前；±0.3）", "—", -0.3, 0.0, 0.3, AN, "docs/plan/自算產業β_20261105.md：敏感度低／高＝採用值 ±0.3")
add("inv_eq", "非營業股票投資（2025-12-31 帳面；上市 40,587＋未上市 23,605）", "JPY M", 0.0, 64192.0, None, D0, YSR + "：其他金融資產中的股票 64,192；DCF 標準規格 3a「非營業權益投資計入」（以帳面計，未扣出售稅負；9-30 分項未揭露）；低＝不計入")
add("pens", "退休福利負債（2026-06-30）", "JPY M", None, 16180.0, None, D0, H1R + "：Liability for retirement benefits 16,180；類債項目，自股權價值扣除")
add("putl", "股票買取義務（2026-06-30；對子公司少數股東）", "JPY M", None, 4006.0, None, D0, H1R + "：第三級公允價值負債 stock purchase obligations 4,006；類債項目")
add("nds_omc", "同業淨負債 ÷ 近四季營收：Omnicom（企業價值口徑對照）", "倍", None, 0.2604, None, DE, "（10,243.1 − 3,796.4）÷ 24,757；來源同 de_omc")
add("nds_pub", "同業淨負債 ÷ 近四季營收：Publicis（企業價值口徑對照）", "倍", None, 0.067, None, DE, "（3,326 − 2,111）÷ 18,129；來源同 de_pub")
add("nds_wpp", "同業淨負債 ÷ 近四季營收：WPP（企業價值口徑對照）", "倍", None, 0.2211, None, DE, "2,935 ÷ 13,272；來源同 de_wpp")
add("nds_hav", "同業淨負債 ÷ 近四季營收：Havas（企業價值口徑對照）", "倍", None, 0.0256, None, DE, "76 ÷ 2,964；來源同 de_hav")
SC = {
 "a32": ("AI 自動化工時占比 FY2032（國際三分部；占 AI 前工時；線性自 a27）", "比例", 0.10, 0.15, 0.25, AS, "三情境分化依據：創意、製作、媒體企劃與 CXM 的自動化強度。unit_economics L_a32 區間 0.15–0.60（Assumed）；與 Omnicom、Publicis 同取區間下段", ""),
 "r": ("價格保留率（被自動化工時中仍向客戶收取的比例）", "比例", 0.50, 0.35, 0.20, AS, "分化依據：計價模式。國際的代理費多按投入工時計價，工時減少時客戶要求降費；日本媒體佣金按媒體量計價（另由 k_jp 降低自動化強度）；unit_economics L_r 0.10–0.70", ""),
 "n32": ("AI 新服務營收占 AI 前國際淨營收 FY2032（線性自 n27）", "比例", 0.08, 0.05, 0.02, AS, "分化依據：AI 製作、資料（Merkle）與 CXM 的 AI 服務能否另外收費；公司稱海外 AI 收入有限", ""),
 "d32": ("客戶自製或改用平台 AI 工具流失的國際淨營收占比 FY2032（線性自 d27）", "比例", 0.03, 0.06, 0.12, AS, "分化依據：客戶把創意與媒體企劃收回自製，或直接用 Meta、Google 的 AI 廣告工具；Americas、EMEA 已有大客戶流失（2026 第三季 Americas −6.5%、EMEA −7.1%）", ""),
 "u32": ("AI 對日本淨營收的淨效果 FY2032（相對 AI 前路徑；線性自 u27）", "比例", 0.05, 0.02, -0.03, AS, "分化依據：日本客戶的 AI 解決方案與數位轉型需求增量，或平台自助投放與電視廣告式微繞過代理商；無量化證據", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
SCN_RNG = {  # 情境輸入的敏感度區間：以相鄰情境的值為界，最外側再往外推一段（Assumed；只供 Sens 頁一次動一個）
 "a32": ((0.05, 0.15), (0.10, 0.25), (0.15, 0.40)), "r": ((0.35, 0.65), (0.20, 0.50), (0.10, 0.35)), "n32": ((0.05, 0.11), (0.02, 0.08), (0.0, 0.05)),
 "d32": ((0.0, 0.06), (0.03, 0.12), (0.06, 0.18)), "u32": ((0.02, 0.08), (-0.03, 0.05), (-0.08, 0.02)),
}
for k, v in SETS.items():
    for i, row in enumerate(INP):
        if row[0] == k: INP[i] = row[:4] + (v,) + row[5:]
    for p in SC:
        for j, s in enumerate("ABC"):
            if k == (f"{p}{s}" if p == "tp_w" else f"{p}_{s}"):
                t = list(SC[p]); t[2 + j] = v; SC[p] = tuple(t)

ws = SH["In"]
ws["A1"] = "電通集團 個股模型 輸入頁（藍字＝輸入；黑字＝公式）。金額 JPY M（百萬日圓，另註者除外），會計年度＝日曆年，IFRS。季報公司：最新財報為 2026 第三季（前三季）。"
ws["A2"] = "基準欄 E 進主模型；D／F（敏感度低／高）只用於 Sens 頁一次動一個參數，不進目標價。情境專屬列（鍵尾 _A／_B／_C）由「情境驅動對照」節並列。本版未做事前驗證。"
for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "來源誘因"], 1):
    c = ws.cell(3, j, h); c.font = BOLD; c.fill = HDR
IR = {}
r = 4
for key, label, unit, lo, base, hi, tag, src, inc in INP:
    IR[key] = r
    ws.cell(r, 1, key); ws.cell(r, 2, label); ws.cell(r, 3, unit)
    for col, v in ((4, lo), (5, base), (6, hi)):
        if v is not None:
            c = ws.cell(r, col, v); c.font = BLUE
            if isinstance(v, datetime.date): c.number_format = "yyyy-mm-dd"
    ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
    r += 1
for pre, (label, unit, a, b, c_, tag, src, inc) in SC.items():
    for s, v in zip("ABC", (a, b, c_)):
        k = f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}"
        IR[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, f"情境 {s}：{label}"); ws.cell(r, 3, unit)
        for col, v_ in zip((4, 6), SCN_RNG.get(pre, ((None, None),) * 3)["ABC".index(s)]):
            if v_ is not None: ws.cell(r, col, v_).font = BLUE
        ws.cell(r, 5, v).font = BLUE; ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, inc)
        r += 1
r += 1
ws.cell(r, 1, "J. 情境驅動對照（純展示；A 樂觀／B 基準／C 保守）").font = BOLD
r += 1
for j, h in enumerate(["鍵", "項目", "單位", "情境 A", "情境 B", "情境 C", "標記", "說明"], 1): ws.cell(r, j, h).font = BOLD
SCN_H = r; r += 1
SCN_ROWS = {}
SCNK = (("a32", "scn_a32"), ("r", "scn_r"), ("n32", "scn_n32"), ("d32", "scn_d32"), ("u32", "scn_u32"), ("tp_w", "scn_w"))
for pre, key in SCNK:
    ks = [f"{pre}{s}" if pre == "tp_w" else f"{pre}_{s}" for s in "ABC"]
    ws.cell(r, 1, key); ws.cell(r, 2, SC[pre][0]); ws.cell(r, 3, SC[pre][1])
    for j, k in zip((4, 5, 6), ks): ws.cell(r, j, f"=E{IR[k]}")
    ws.cell(r, 7, "Derived"); ws.cell(r, 8, "引用 In 頁 " + "／".join(ks) + "；三情境並排，只引用上方輸入列")
    SCN_ROWS[key] = r; r += 1


def I(key): return f"In!$E${IR[key]}"


# ---------------- Q 頁
YEARS = ["FY2024", "FY2025", "FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"]
YC = {y: "CDEFGHIJK"[i] for i, y in enumerate(YEARS)}
HIST = ["FY2024", "FY2025"]
FC = YEARS[2:]
Q = SH["Q"]
Q["A1"] = "Q 頁：公司公告的歷史數字（JPY M；IFRS）。電通為季報公司；年度、上半年與前三季皆有損益。每列單一標記。"
Q["A2"] = "營收（revenue）減營業成本（cost of sales，多為轉嫁的製作與媒體成本）＝淨營收（net revenue；公司稱 gross profit），是公司管理與指引口徑。調整後營業利益（underlying operating profit）排除收購無形資產攤銷、事業轉型費用、減損與資產出售損益，是公司自訂口徑（Interested-party）。"
for j, h in enumerate(["指標", "FY2024", "FY2025", "單位", "來源", "標記", "來源誘因"], 1): Q.cell(3, j, h).font = BOLD
QR = {}
SAA = "StockAnalysis 年度損益表 https://stockanalysis.com/quote/tyo/4324/financials/（轉載公司 IFRS 報表）"
qdata = [
 ("rev", "營收", 1410961, 1435245, "JPY M", FY25 + "；FY2024：" + SAA, D0, ""),
 ("nr", "淨營收（net revenue）", 1201648, 1197530, "JPY M", FY25 + "；FY2024：" + IRP + " 1,201.6bn、" + SAA, D0, ""),
 ("pt", "營業成本（營收 − 淨營收）", "=B4-B5", "=C4-C5", "JPY M", "Derived：營收 − 淨營收", DE, ""),
 ("opu", "調整後營業利益（underlying）", 176200, 172536, "JPY M", FY25 + "；FY2024：" + IRP + " 176.2bn（十億位）", D0, ""),
 ("op", "營業利益（IFRS；含商譽減損）", -125000, -289212, "JPY M", FY25 + "；FY2024：" + IRP + " (125.0)bn（十億位）", D0, ""),
 ("adj", "調整項合計（收購攤銷、事業轉型費用、減損、出售損益；調整後 − IFRS）", "=B7-B8", "=C7-C8", "JPY M", "Derived", DE, ""),
 ("imp", "其中商譽減損", None, 396100, "JPY M", FY25 + "：FY2025 第二季 86.0bn＋第四季 310.1bn（Americas 230.8、EMEA 79.3）＝396.1bn", D0, ""),
 ("ebt", "稅前利益", -139826, -306856, "JPY M", SAA + " 稅前利益率 −9.91%／−21.38% × 營收（Derived）", DE, ""),
 ("ni", "歸屬母公司淨利", -192172, -327601, "JPY M", FY25 + "；FY2024：" + SAA, D0, ""),
 ("nopu", "調整後歸屬母公司淨利（underlying）", 92900, 93500, "JPY M", IRP + "（十億位）", D0, ""),
 ("eps", "基本 EPS（IFRS）", -734.56, -1262.04, "JPY/股", FY25 + "；FY2024：" + SAA, D0, ""),
 ("dpsh", "每股股利", 139.5, 0, "JPY/股", DIVR, D0, ""),
 ("ocf", "營業現金流", None, 117972, "JPY M", YSR + "合併現金流量表", D0, ""),
 ("capex", "資本支出", None, 26916, "JPY M", YSR + "合併現金流量表：固定資產取得支出", D0, ""),
 ("org", "淨營收有機成長", -0.001, 0.005, "比例", IRP, D0, ""),
 ("hc", "期末員工數（千人，約）", None, 72.4, "千人", IRP, IP, "公司自揭約數"),
]
rr = 4
for key, lab, a, b, unit, src, tag, inc in qdata:
    QR[key] = rr
    Q.cell(rr, 1, lab)
    for j, v in zip((2, 3), (a, b)):
        if v is not None: Q.cell(rr, j, v).font = BLUE
        else: Q.cell(rr, j, "未取得")
    Q.cell(rr, 4, unit); Q.cell(rr, 5, src); Q.cell(rr, 6, tag); Q.cell(rr, 7, inc)
    rr += 1
assert QR["rev"] == 4 and QR["nr"] == 5 and QR["opu"] == 7 and QR["op"] == 8
CHKQ = []
for lab, f in (("核對：營收 − 營業成本 − 淨營收（應為 0）", "{c}%d-{c}%d-{c}%d" % (QR["rev"], QR["pt"], QR["nr"])),
               ("核對：調整後營業利益 − 調整項 − IFRS 營業利益（應為 0）", "{c}%d-{c}%d-{c}%d" % (QR["opu"], QR["adj"], QR["op"]))):
    Q.cell(rr, 1, lab)
    for j, col in zip((2, 3), "BC"): Q.cell(rr, j, "=ROUND(" + f.format(c=col) + ",3)")
    CHKQ.append(rr); rr += 1
rr += 1
Q.cell(rr, 1, "FY2025 分部（JPY M；淨營收與調整後營業利益率）").font = BOLD; rr += 1
for j, h in enumerate(["分部", "淨營收", "調整後營業利益率", "調整後營業利益（Derived）", "來源", "標記", "占淨營收", "有機成長"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
SEGQ = {}
for k, nm, org in (("jp", "日本", 0.062), ("am", "Americas", -0.030), ("em", "EMEA", -0.018), ("ap", "APAC", -0.068)):
    SEGQ[k] = rr
    Q.cell(rr, 1, nm); Q.cell(rr, 2, f"={I('f25_' + k)}"); Q.cell(rr, 3, f"={I('m25_' + k)}"); Q.cell(rr, 4, f"=B{rr}*C{rr}"); Q.cell(rr, 5, IRP); Q.cell(rr, 6, D0); Q.cell(rr, 8, org).font = BLUE
    Q.cell(rr, 7, f"=B{rr}/$C${QR['nr']}")
    rr += 1
Q.cell(rr, 1, "四分部合計"); Q.cell(rr, 2, f"=SUM(B{SEGQ['jp']}:B{SEGQ['ap']})"); Q.cell(rr, 4, f"=SUM(D{SEGQ['jp']}:D{SEGQ['ap']})"); SEGQ["sum"] = rr; rr += 1
Q.cell(rr, 1, "其他、總部與消除（集團 − 四分部合計；淨營收／調整後營業利益）"); Q.cell(rr, 2, f"=C{QR['nr']}-B{SEGQ['sum']}"); Q.cell(rr, 4, f"=C{QR['opu']}-D{SEGQ['sum']}"); SEGQ["oth"] = rr; rr += 1
rr += 1
Q.cell(rr, 1, "2026 前三季實績（JPY M）").font = BOLD; rr += 1
for j, h in enumerate(["指標", "2025 前三季", "2026 前三季", "單位", "來源", "標記", "來源誘因", "年增"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
Q9R = {}
m9data = [
 ("q_rev", "營收", 1014316, f"={I('m9_rev')}", "JPY M", Q3T, D0, ""),
 ("q_nr", "淨營收", f"={I('m9_nr25')}", f"={I('m9_nr')}", "JPY M", Q3T, D0, ""),
 ("q_opu", "調整後營業利益", f"={I('m9_opu25')}", f"={I('m9_opu')}", "JPY M", Q3T + "（公司揭露實績；公司自訂調整口徑，非 IFRS）", D0, ""),
 ("q_op", "營業利益（IFRS）", -7447, f"={I('m9_op')}", "JPY M", Q3T, D0, ""),
 ("q_ebt", "稅前利益", -19035, f"={I('m9_ebt')}", "JPY M", Q3T + "（2025 年含第二季商譽減損 86.0bn）", D0, ""),
 ("q_ni", "歸屬母公司淨利", -61531, f"={I('m9_ni')}", "JPY M", Q3T, D0, ""),
 ("q_jp", "淨營收：日本", f"={I('m9_jp')}/(1+{I('y9_jp')})", f"={I('m9_jp')}", "JPY M", Q3T + "分部資訊（2025 欄＝2026 ÷ (1＋年增)，還原為原檔的分部金額）", D0, ""),
 ("q_am", "淨營收：Americas", f"={I('m9_am')}/(1+{I('y9_am')})", f"={I('m9_am')}", "JPY M", Q3T + "分部資訊", D0, ""),
 ("q_em", "淨營收：EMEA", f"={I('m9_em')}/(1+{I('y9_em')})", f"={I('m9_em')}", "JPY M", Q3T + "分部資訊", D0, ""),
 ("q_ap", "淨營收：APAC", f"={I('m9_ap')}/(1+{I('y9_ap')})", f"={I('m9_ap')}", "JPY M", Q3T + "分部資訊", D0, ""),
 ("q_ojp", "調整後營業利益：日本", 87792, f"={I('o9_jp')}", "JPY M", Q3T + "（公司揭露實績；公司自訂調整口徑，非 IFRS）", D0, ""),
 ("q_oam", "調整後營業利益：Americas", 52384, f"={I('o9_am')}", "JPY M", Q3T + "（公司揭露實績；公司自訂調整口徑，非 IFRS）", D0, ""),
 ("q_oem", "調整後營業利益：EMEA", 14899, f"={I('o9_em')}", "JPY M", Q3T + "（公司揭露實績；公司自訂調整口徑，非 IFRS）", D0, ""),
 ("q_oap", "調整後營業利益：APAC", -5694, f"={I('o9_ap')}", "JPY M", Q3T + "（公司揭露實績；公司自訂調整口徑，非 IFRS）", D0, ""),
]
for key, lab, a, b2, unit, src, tag, inc in m9data:
    Q9R[key] = rr
    Q.cell(rr, 1, lab)
    if a is not None: Q.cell(rr, 2, a).font = BLUE
    else: Q.cell(rr, 2, "未取得")
    Q.cell(rr, 3, b2).font = BLUE
    Q.cell(rr, 8, f'=IF(ISNUMBER(B{rr}),C{rr}/B{rr}-1,"—")' if a is not None else "—"); Q.cell(rr, 4, unit); Q.cell(rr, 5, src); Q.cell(rr, 6, tag); Q.cell(rr, 7, inc)
    rr += 1
Q.cell(rr, 1, "前三季其他、總部與消除：淨營收（集團 − 四分部）"); Q.cell(rr, 2, f"=B{Q9R['q_nr']}-SUM(B{Q9R['q_jp']}:B{Q9R['q_ap']})"); Q.cell(rr, 3, f"=C{Q9R['q_nr']}-SUM(C{Q9R['q_jp']}:C{Q9R['q_ap']})"); Q9R["q_ot"] = rr; rr += 1
Q.cell(rr, 1, "前三季其他、總部與消除：調整後營業利益（集團 − 四分部）"); Q.cell(rr, 2, f"=B{Q9R['q_opu']}-SUM(B{Q9R['q_ojp']}:B{Q9R['q_oap']})"); Q.cell(rr, 3, f"=C{Q9R['q_opu']}-SUM(C{Q9R['q_ojp']}:C{Q9R['q_oap']})"); Q9R["q_oc"] = rr; rr += 1
Q.cell(rr, 1, "2025 第四季淨營收（FY2025 − 2025 前三季）"); Q.cell(rr, 3, f"=C{QR['nr']}-B{Q9R['q_nr']}"); Q9R["q4nr25"] = rr; rr += 1
Q.cell(rr, 1, "2025 第四季調整後營業利益率（季節性：第四季為全年高點）"); Q.cell(rr, 3, f"=(C{QR['opu']}-B{Q9R['q_opu']})/C{Q9R['q4nr25']}"); Q9R["q4m25"] = rr; rr += 1
Q.cell(rr, 1, "第四季季節性加碼（2025 第四季利益率 − FY2025 全年利益率）"); Q.cell(rr, 3, f"=C{Q9R['q4m25']}-C{QR['opu']}/C{QR['nr']}"); Q9R["sea"] = rr; rr += 1
Q.cell(rr, 1, "對照：2026 上半年分部調整後營業利益合計（日本 60,409＋Americas 29,398＋EMEA 12,143＋APAC −3,213＋總部 −26,754）− 公司揭露 71,982（差 1 為進位）"); Q.cell(rr, 3, "=60409+29398+12143-3213-26754-71982"); rr += 1
Q.cell(rr, 1, "淨營收有機成長（公司口徑，Interested-party）：FY2025 +0.5%（日本 +6.2%、Americas −3.0%、EMEA −1.8%、APAC −6.8%）；2026 前三季 −1.0%（日本 +2.5%、Americas −5.5%、EMEA −2.6%、APAC +0.7%）；2026 第三季 −3.7%（日本 −2.4%、Americas −6.5%、EMEA −7.1%、APAC +10.3%）。"); rr += 1
Q.cell(rr, 1, "同業對照（各公司公告）：Publicis 前九月淨營收有機 +4.8%；Omnicom 前三季核心有機 +5.8%；WPP 前三季 LFL −3.9%；Havas Q3 有機 +2.4%。博報堂 DY（2433.T）不在收盤檔，未列。")
Q_END = rr


def QH(key, y): return f"Q!${'BC'[HIST.index(y)]}${QR[key]}"
def Q9(key, col="C"): return f"Q!${col}${Q9R[key]}"


SEGK = ("jp", "am", "em", "ap")
SEGN = {"jp": "日本", "am": "Americas", "em": "EMEA", "ap": "APAC"}
INTL = ("am", "em", "ap")
# ---------------- Seg 頁（命題模組；原型 L＋A）
S = SH["Seg"]
S["A1"] = ("命題模組（原型 L＋A）：淨營收＝日本（媒體佣金為主；工時自動化強度 k_jp、AI 淨效果 u）＋Americas、EMEA、APAC（按工時計價為主；AI 後扣定價侵蝕與客戶自製流失、加 AI 新服務）＋其他與消除；營收＝淨營收＋營業成本（轉嫁）。"
           "AI 淨效果（淨營收口徑）＝新服務 − 定價侵蝕 − 自製流失 ＋ 日本淨增量 − 推論成本（Tokenomics v22.6 快照）。分部調整後營業利益＝AI 後淨營收 ×（分部利益率＋人事成本率）− 人事成本率 × AI 後所需人力對應的淨營收。")
S["A2"] = ("FY2026 為基期（前三季實績＋第四季估計）；a、n、d、u 皆為相對基期的增量，三情境自 FY2027 起以 a32、r、n32、d32、u32 分化；國際三分部另加重組改善 mi_d，總部費用按 cen_cut 削減。FY2025 欄只列實績淨營收，FY2024 欄空白。")
SEGLAB = ["t", "core", "jp0", "am0", "em0", "ap0", "a", "ajp", "n", "d", "u", "eros", "dis", "incr", "m_incr", "hc0", "rate", "hauto", "tasks", "cps", "inf", "net", "hc_ai",
          "seg_jp", "seg_am", "seg_em", "seg_ap", "rev", "otn", "nr", "pt", "gross",
          "m_jp", "m_am", "m_em", "m_ap", "op_jp", "op_am", "op_em", "op_ap", "cen", "opu", "chk1"]
LABS = {"t": "年序（FY2026＝0）", "core": "四分部淨營收（FY2025 實績；FY2026 前三季實績＋第四季估計）",
        "jp0": "AI 前日本淨營收", "am0": "AI 前 Americas 淨營收", "em0": "AI 前 EMEA 淨營收", "ap0": "AI 前 APAC 淨營收",
        "a": "自動化工時占比 a（國際三分部；相對 FY2026 基期）", "ajp": "日本自動化工時占比（a × k_jp）", "n": "AI 新服務占 AI 前國際淨營收 n", "d": "客戶自製與平台自助流失占比 d（國際）",
        "u": "AI 對日本的淨效果 u（相對 AI 前路徑）",
        "eros": "AI 淨效果之一：定價侵蝕（自動化工時 ×（1−價格保留率）；四分部合計）", "dis": "AI 淨效果之二：客戶自製與平台自助流失（國際 × d）",
        "incr": "AI 淨效果之三：AI 新服務營收增量（國際 × n）", "m_incr": "AI 淨效果之四：日本淨增量（日本 × u）",
        "hc0": "AI 前人力（千人）", "rate": "每工時淨營收（FY2026 反推；JPY/小時）", "hauto": "被自動化工時（百萬小時）", "tasks": "代理任務數（百萬件）",
        "cps": "每成功任務推論成本（JPY；Tokenomics 美元價 × 匯率）", "inf": "AI 淨效果之五：推論成本（Tokenomics 市場價）",
        "net": "AI 淨效果（新服務 − 侵蝕 − 流失 ＋ 日本淨增量 − 推論成本；淨營收口徑）", "hc_ai": "AI 後所需人力（千人）",
        "seg_jp": "日本", "seg_am": "Americas", "seg_em": "EMEA", "seg_ap": "APAC", "rev": "四分部淨營收（AI 後）",
        "otn": "其他與消除（淨營收；FY2026 前三季年化，之後持平）", "nr": "淨營收（net revenue；四分部＋其他）", "pt": "營業成本（轉嫁；淨營收 × FY2026 比率）", "gross": "營收（淨營收＋營業成本）",
        "m_jp": "日本調整後營業利益率（AI 前路徑）", "m_am": "Americas 調整後營業利益率（AI 前路徑；含重組改善）", "m_em": "EMEA 調整後營業利益率（AI 前路徑；含重組改善）", "m_ap": "APAC 調整後營業利益率（AI 前路徑；含重組改善）",
        "op_jp": "日本調整後營業利益（AI 後）", "op_am": "Americas 調整後營業利益（AI 後）", "op_em": "EMEA 調整後營業利益（AI 後）", "op_ap": "APAC 調整後營業利益（AI 後）",
        "cen": "總部、其他與消除（調整後營業利益；FY2026 前三季年化，之後按 cen_cut 削減）", "opu": "調整後營業利益（四分部＋總部 − 推論成本）",
        "chk1": "檢查：四分部＋其他 − 淨營收"}
PTR = f"(({I('m9_rev')}-{I('m9_nr')})/{I('m9_nr')})"   # 營業成本占淨營收（2026 前三季）
SR = {}
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：自動化低、價格保留高、新服務多、流失少、日本 AI 增量大','B':'基準','C':'保守：自動化高、價格保留低、新服務少、流失多、日本被平台分流'}[s] }）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "JPY M 除另註")
    rows = {k: r0 + 2 + i for i, k in enumerate(SEGLAB)}
    SR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items(): S.cell(rw, 1, LABS[k])
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        P = lambda k: f"{p}{rows[k]}"
        if y == "FY2024":
            continue
        if y == "FY2025":
            S[R("core")] = f"=Q!$B${SEGQ['sum']}"
            for k in SEGK: S[R("seg_" + k)] = f"={I('f25_' + k)}"
            S[R("nr")] = f"={QH('nr', 'FY2025')}"
            continue
        if y == "FY2026":
            S[R("t")] = 0
            for k in SEGK:   # 前三季實績＋2025 第四季（FY2025 − 2025 前三季）×（1＋第四季報告成長）
                S[R(k + "0")] = f"={I('m9_' + k)}+({I('f25_' + k)}-{I('m9_' + k)}/(1+{I('y9_' + k)}))*(1+{I('g4_' + k)})"
                q4 = f"({R(k + '0')}-{I('m9_' + k)})"
                S[R("m_" + k)] = f"=({I('o9_' + k)}+{q4}*({I('m25_' + k)}+{Q9('sea')}+{I('om_q4d')}))/{R(k + '0')}"
            for k in ("a", "ajp", "n", "d", "u", "eros", "dis", "incr", "m_incr", "hauto", "tasks", "inf", "net"): S[R(k)] = 0
            S[R("hc0")] = f"={I('hc26')}"
            S[R("rate")] = f"={R('core')}*1000000/({R('hc0')}*1000*{I('hrs')})"
            S[R("cps")] = f"={I('cps')}*{I('fxj')}"
            S[R("hc_ai")] = f"={R('hc0')}"
            S[R("otn")] = f"={Q9('q_ot')}*4/3"
            S[R("cen")] = f"={Q9('q_oc')}*4/3"
            for k in SEGK: S[R("seg_" + k)] = f"={R(k + '0')}"
            for k in SEGK: S[R("op_" + k)] = f"={R('seg_' + k)}*{R('m_' + k)}"
        else:
            S[R("t")] = f"={P('t')}+1"
            S[R("jp0")] = f"={P('jp0')}*(1+{I('g_jp')})"
            S[R("am0")] = f"={P('am0')}*(1+" + (f"{I('g_am27')})" if y == "FY2027" else f"{I('g_am')})")
            S[R("em0")] = f"={P('em0')}*(1+{I('g_em')})"
            S[R("ap0")] = f"={P('ap0')}*(1+{I('g_ap')})"
            S[R("a")] = f"={I('a27')}+({I('a32_'+s)}-{I('a27')})*({R('t')}-1)/5"
            S[R("ajp")] = f"={R('a')}*{I('k_jp')}"
            S[R("n")] = f"={I('n27')}+({I('n32_'+s)}-{I('n27')})*({R('t')}-1)/5"
            S[R("d")] = f"={I('d27')}+({I('d32_'+s)}-{I('d27')})*({R('t')}-1)/5"
            S[R("u")] = f"={I('u27')}+({I('u32_'+s)}-{I('u27')})*({R('t')}-1)/5"
            I0 = f"({R('am0')}+{R('em0')}+{R('ap0')})"
            S[R("eros")] = f"=({I0}*{R('a')}+{R('jp0')}*{R('ajp')})*(1-{I('r_'+s)})"
            S[R("dis")] = f"={I0}*{R('d')}"
            S[R("incr")] = f"={I0}*{R('n')}"
            S[R("m_incr")] = f"={R('jp0')}*{R('u')}"
            S[R("hc0")] = f"={P('hc0')}*(1+{I('hg')})"
            S[R("rate")] = f"={P('rate')}"
            S[R("hauto")] = f"={R('hc0')}*1000*{I('hrs')}*({I0}*{R('a')}+{R('jp0')}*{R('ajp')})/({I0}+{R('jp0')})/1000000"
            S[R("tasks")] = f"={R('hauto')}/{I('tlen')}"
            S[R("cps")] = f"={I('cps')}*{I('fxj')}*(1+{I('px_dec')})^MAX({R('t')}-1,0)"
            S[R("inf")] = f"={R('tasks')}*{R('cps')}"
            S[R("net")] = f"={R('incr')}-{R('eros')}-{R('dis')}+{R('m_incr')}-{R('inf')}"
            S[R("hc_ai")] = (f"={R('hc0')}*(1-{R('hauto')}*1000000/({R('hc0')}*1000*{I('hrs')})-{R('d')}*{I0}/({I0}+{R('jp0')}))"
                             f"+({R('incr')}+{R('m_incr')}*{I('c_u')})*1000000/({R('rate')}*{I('hrs')})/1000")
            S[R("seg_jp")] = f"={R('jp0')}*(1-{R('ajp')}*(1-{I('r_'+s)}))+{R('m_incr')}"
            for k in INTL: S[R("seg_" + k)] = f"={R(k + '0')}*(1-{R('a')}*(1-{I('r_'+s)})-{R('d')}+{R('n')})"
            E = lambda k: f"$E${rows[k]}"
            S[R("m_jp")] = f"={E('m_jp')}"
            for k in INTL: S[R("m_" + k)] = f"={E('m_' + k)}+{I('mi_am' if k == 'am' else 'mi_d')}*MIN({R('t')},2)/2"
            SL = I("salr")
            S[R("op_jp")] = f"={R('seg_jp')}*({R('m_jp')}+{SL})-{SL}*({R('jp0')}*(1-{I('cs')}*{R('ajp')})+{I('c_u')}*{R('m_incr')})"
            for k in INTL:
                S[R("op_" + k)] = f"={R('seg_' + k)}*({R('m_' + k)}+{SL})-{SL}*{R(k + '0')}*(1-{I('cs')}*{R('a')}-{R('d')}+{R('n')})"
            S[R("otn")] = f"={P('otn')}"
            S[R("cen")] = f"={E('cen')}*(1-{I('cen_cut')}*MIN({R('t')},2)/2)"
        S[R("rev")] = "=" + "+".join(R("seg_" + k) for k in SEGK)
        S[R("core")] = f"={R('rev')}"
        S[R("nr")] = f"={R('rev')}+{R('otn')}"
        S[R("pt")] = f"={R('nr')}*{PTR}"
        S[R("gross")] = f"={R('nr')}+{R('pt')}"
        S[R("opu")] = "=" + "+".join(R("op_" + k) for k in SEGK) + f"+{R('cen')}-{R('inf')}"
        S[R("chk1")] = f"=ROUND({'+'.join(R('seg_' + k) for k in SEGK)}+{R('otn')}-{R('nr')},6)"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：推論成本取 Tokenomics 市場價（有效牌價，美元，以現價日美元兌日圓換算）；公司未揭露 token 量與代理任務量，每任務 token 取 Tokenomics 任務 5 值（類比）。分部淨營收與利益率為公司揭露（前三季取決算短信原檔）；第四季分部利益率＝FY2025 分部利益率＋第四季季節性加碼（集團口徑）＋om_q4d，屬假設。").font = BOLD

# ---------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表：公司以淨營收（營收扣營業成本）與調整後營業利益管理；淨營收依四個報告分部（日本、Americas、EMEA、APAC）＋其他與消除呈現。JPY M；IFRS。"
P["A2"] = ("FY2024A–FY2025A 取自 Q 頁；FY2026E＝前三季實績＋第四季估計（Seg 頁：各分部第四季淨營收＝2025 第四季 ×（1＋第四季報告成長），利益率＝FY2025 分部利益率＋第四季季節性加碼＋om_q4d）；"
           "IFRS 營業利益＝調整後營業利益 − 收購無形資產攤銷 − 事業轉型與一次性費用 ＋ 一次性利得（FY2026 前三季的銀座大樓等出售利益，不進 NOPAT）；FY2027E 起分部利益由 Seg 頁 AI 後公式算出。")
PLB = ["core", "otn", "nr", "ptr", "rev", "segop", "cen", "inf", "om", "am", "imp", "gain", "ebit", "ebita", "nopat", "da", "capex", "lease", "dwc", "acq", "fcff", "oth", "ebt", "taxx", "ni", "nci", "ni_own", "shs", "eps", "cfin", "gate"]
PLL = {"core": "四分部淨營收", "otn": "其他與消除淨營收", "nr": "淨營收（net revenue）", "ptr": "營業成本（轉嫁）", "rev": "營收",
       "segop": "四分部調整後營業利益合計（AI 後）", "cen": "總部、其他與消除", "inf": "推論成本（Tokenomics 市場價）",
       "om": "調整後營業利益（underlying；公司口徑）", "am": "收購無形資產攤銷", "imp": "事業轉型、減損與一次性費用", "gain": "一次性利得（資產出售等；不進 NOPAT）",
       "ebit": "營業利益（IFRS）", "ebita": "EBITA（營業利益＋收購無形資產攤銷）", "nopat": "NOPAT（（營業利益 − 一次性利得）×(1−稅率)；股票薪酬已在費用內，不加回）",
       "da": "折舊與攤銷（含使用權資產與收購無形資產）", "capex": "資本支出", "lease": "租賃付款（本金＋利息）", "dwc": "營運資金增加", "acq": "併購現金",
       "fcff": "無槓桿自由現金流 FCFF（NOPAT＋折舊攤銷−資本支出−租賃付款−營運資金增加−併購）", "oth": "財務收支與權益法淨額", "ebt": "稅前利益", "taxx": "所得稅",
       "ni": "淨利（含非控制權益）", "nci": "非控制權益", "ni_own": "歸屬母公司淨利", "shs": "稀釋股數（M）", "eps": "EPS（IFRS 稀釋，日圓）",
       "cfin": "現金財務收支（財務收支與權益法淨額，扣回租賃利息〔租賃付款已在 FCFF 扣〕）",
       "gate": "收支（FCFF＋稅後現金財務收支−股利）"}
PR = {}
BASE0 = 70
for si, s in enumerate("ABC"):
    r0 = BASE0 + si * (len(PLB) + 4)
    P.cell(r0, 1, f"情境 {s} 損益與現金流").font = BOLD
    for y, c in YC.items():
        P[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); P[f"{c}{r0+1}"].font = BOLD
    rows = {k: r0 + 2 + i for i, k in enumerate(PLB)}
    PR[s] = rows | {"hdr": r0 + 1}
    for k, rw in rows.items(): P.cell(rw, 1, f"情境 {s}｜{PLL[k]}")
    sr = SR[s]
    for y, c in YC.items():
        p = chr(ord(c) - 1)
        R = lambda k: f"{c}{rows[k]}"
        Pv = lambda k: f"{p}{rows[k]}"
        if y in HIST:
            P[R("nr")] = f"={QH('nr', y)}"; P[R("ptr")] = f"={QH('pt', y)}"; P[R("rev")] = f"={QH('rev', y)}"
            P[R("core")] = f"=Q!$B${SEGQ['sum']}" if y == "FY2025" else "—"
            P[R("otn")] = f"=Q!$B${SEGQ['oth']}" if y == "FY2025" else "—"
            P[R("segop")] = f"=Q!$D${SEGQ['sum']}" if y == "FY2025" else "—"
            P[R("cen")] = f"=Q!$D${SEGQ['oth']}" if y == "FY2025" else "—"
            P[R("inf")] = 0
            P[R("om")] = f"={QH('opu', y)}"
            P[R("am")] = "未取得"; P[R("gain")] = "未取得"
            P[R("imp")] = f"={QH('adj', y)}"
            P[R("ebit")] = f"={QH('op', y)}"; P[R("ebita")] = "未取得"
            P[R("da")] = "未取得"; P[R("capex")] = f"={QH('capex', y)}" if y == "FY2025" else "未取得"; P[R("lease")] = "未取得"; P[R("acq")] = "未取得"
            P[R("oth")] = f"={QH('ebt', y)}-{QH('op', y)}"; P[R("ebt")] = f"={QH('ebt', y)}"; P[R("taxx")] = "未取得"
            P[R("ni")] = "未取得"; P[R("nci")] = "未取得"; P[R("ni_own")] = f"={QH('ni', y)}"
            P[R("shs")] = "未取得"; P[R("eps")] = f"={QH('eps', y)}"
            continue
        P[R("core")] = f"=Seg!{c}{sr['rev']}"
        P[R("otn")] = f"=Seg!{c}{sr['otn']}"
        P[R("nr")] = f"={R('core')}+{R('otn')}"
        P[R("ptr")] = f"=Seg!{c}{sr['pt']}"
        P[R("rev")] = f"={R('nr')}+{R('ptr')}"
        P[R("segop")] = "=" + "+".join(f"Seg!{c}{sr['op_' + k]}" for k in SEGK)
        P[R("cen")] = f"=Seg!{c}{sr['cen']}"
        P[R("inf")] = f"=Seg!{c}{sr['inf']}"
        P[R("om")] = f"={R('segop')}+{R('cen')}-{R('inf')}"
        if y == "FY2026":
            P[R("am")] = f"={I('am_h1')}*2"
            P[R("gain")] = f"={I('h1_gain')}"
            # 前三季的轉型與一次性費用由調節推回（調整後 − IFRS ＋ 利得 − 前三季攤銷），加第四季估計
            P[R("imp")] = f"={I('m9_opu')}-{I('m9_op')}+{I('h1_gain')}-{I('am_h1')}*1.5+{I('rx_q4')}"
        else:
            P[R("am")] = f"={I('am_run')}"
            P[R("gain")] = 0
            P[R("imp")] = f"={I('rx27')}" if y == "FY2027" else f"={I('rx_run')}"
        P[R("ebit")] = f"={R('om')}-{R('am')}-{R('imp')}+{R('gain')}"
        P[R("ebita")] = f"={R('ebit')}+{R('am')}"
        P[R("nopat")] = f"=MAX(0,{R('ebit')}-{R('gain')})*(1-{I('tax')})+MIN(0,{R('ebit')}-{R('gain')})"
        P[R("da")] = f"={R('nr')}*{I('dep_r')}+{R('am')}"
        P[R("capex")] = f"={R('nr')}*{I('capex_pct')}"
        P[R("lease")] = f"={R('nr')}*{I('lease_pct')}"
        P[R("dwc")] = f"=(1-{I('wc_q4r')})*{I('m9_wc')}" if y == "FY2026" else f"={I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("acq")] = f"={I('m9_acq')}+{I('acq_q4')}" if y == "FY2026" else f"={I('acq_run')}"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('lease')}-{R('dwc')}-{R('acq')}"
        P[R("oth")] = f"={I('oth9')}+{I('q4_fin')}" if y == "FY2026" else f"={I('oth_net')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("taxx")] = f"={I('m9_tax')}+MAX(0,{R('ebt')}-{I('m9_ebt')})*{I('tax')}" if y == "FY2026" else f"=MAX(0,{R('ebt')})*{I('tax')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("nci")] = (f"={I('m9_nci')}+({R('ni')}-({I('m9_ebt')}-{I('m9_tax')}))*{I('nci_pct')}" if y == "FY2026" else f"={R('ni')}*{I('nci_pct')}")
        P[R("ni_own")] = f"={R('ni')}-{R('nci')}"
        P[R("shs")] = f"={I('sh26')}" if y == "FY2026" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni_own')}/{R('shs')}"
        P[R("cfin")] = f"={R('oth')}+{R('lease')}*{I('li_pct')}"
        P[R("gate")] = f"={R('fcff')}+{R('cfin')}*(1-{I('tax')})-" + (f"{I('dps')}" if y == "FY2026" else f"{I('dps_f')}") + f"*{R('shs')}"
    for y in HIST:   # 歷史年度 NOPAT／FCFF 只作參考
        c = YC[y]
        P[f"{c}{rows['nopat']}"] = "—"; P[f"{c}{rows['dwc']}"] = "—"; P[f"{c}{rows['fcff']}"] = "—"; P[f"{c}{rows['cfin']}"] = "—"; P[f"{c}{rows['gate']}"] = "—"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（IFRS 稀釋，日圓）", "淨利年增率"]
P.cell(4, 1, "標準損益表（IFRS；JPY M，EPS 為日圓；情境 B）：FY2024A–FY2025A 實績、FY2026E–FY2032E 預測；營業成本＝轉嫁成本（營收 − 淨營收）；毛利＝淨營收；營業費用＝毛利 − 營業利益").font = BOLD
for y, c in YC.items():
    P[f"{c}5"] = y + ("A" if y in HIST else "E"); P[f"{c}5"].font = BOLD
P.cell(5, 1, "項目")
STR = {n: 6 + i for i, n in enumerate(STD)}
for n, rw in STR.items(): P.cell(rw, 1, n)
for y, c in YC.items():
    p = chr(ord(c) - 1)
    ref = lambda k: f"{c}{b[k]}"
    P[f"{c}{STR['營收']}"] = f"={ref('rev')}"
    P[f"{c}{STR['營收年增率']}"] = f"={c}{STR['營收']}/{p}{STR['營收']}-1" if y != "FY2024" else "未找到"
    P[f"{c}{STR['營業成本']}"] = f"={ref('ptr')}"; P[f"{c}{STR['毛利']}"] = f"={c}{STR['營收']}-{c}{STR['營業成本']}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={c}{STR['毛利']}-{ref('ebit')}"; P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"; P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"
    P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}" if y not in HIST else "未取得"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni_own')}"; P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（IFRS 稀釋，日圓）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y not in ("FY2024", "FY2026") else ("未找到" if y == "FY2024" else "—")
P.cell(STR["淨利年增率"] + 1, 1, "營業利益率以營收為分母；公司口徑的調整後營業利益率以淨營收為分母，見下方「調整後營業利益率」列。FY2024 年增率需 FY2023 同口徑資料，本表未列（未找到）；FY2026 對 FY2025（商譽減損虧損）的淨利年增率無意義，列「—」。")
OMR = STR["淨利年增率"] + 2
P.cell(OMR, 1, "調整後營業利益率（分母為 net revenue；公司指引口徑）")
for y, c in YC.items(): P[f"{c}{OMR}"] = f"={c}{b['om']}/{c}{b['nr']}"
P.cell(23, 1, "營收依報告分部（情境 B；四分部為公司揭露的淨營收，其他與消除為集團減四分部；營業成本為轉嫁成本）").font = BOLD
SEGP = {"營收：日本": "seg_jp", "營收：Americas": "seg_am", "營收：EMEA": "seg_em", "營收：APAC": "seg_ap", "營收：其他與消除": "otn", "營收：營業成本（轉嫁）": "pt", "營收合計": None}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw; P.cell(rw, 1, lab)
    for y, c in YC.items():
        if y == "FY2024":
            P[f"{c}{rw}"] = f"={QH('rev', y)}" if lab == "營收合計" else ("—")
            continue
        if y == "FY2025":
            if lab == "營收合計": P[f"{c}{rw}"] = f"=SUM({c}{rw-6}:{c}{rw-1})"
            elif k == "otn": P[f"{c}{rw}"] = f"=Q!$B${SEGQ['oth']}"
            elif k == "pt": P[f"{c}{rw}"] = f"={QH('pt', y)}"
            else: P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
            continue
        if k: P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
        else: P[f"{c}{rw}"] = f"=SUM({c}{rw-6}:{c}{rw-1})"
CK = 24 + len(SEGP) + 1
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
CHKL = ["檢查：分部營收合計 − 合併營收", "檢查：分部營收合計 − 公司揭露合併營收（歷史年度）", "檢查：營收 − 營業成本 − 營業費用 − 營業利益", "檢查：三情境分部合計 − 淨營收"]
for i, l in enumerate(CHKL): P.cell(CK + i, 1, l)
for y, c in YC.items():
    P[f"{c}{CK}"] = f"=ROUND({c}{SPR['營收合計']}-{c}{STR['營收']},6)"
    P[f"{c}{CK+1}"] = f"=ROUND({c}{SPR['營收合計']}-{QH('rev', y)},6)" if y in HIST else 0
    P[f"{c}{CK+2}"] = f"=ROUND({c}{STR['營收']}-{c}{STR['營業成本']}-{c}{STR['營業費用']}-{c}{STR['營業利益']},6)"
    P[f"{c}{CK+3}"] = 0 if y in HIST else "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
P.cell(CK + 5, 1, "註：電通的報告分部為日本、Americas、EMEA、APAC 四個（IFRS 8）；本模型直接以四分部呈現淨營收與調整後營業利益。FY2024 分部金額本表未回填（FY2024 只列合計）；FY2025 分部淨營收取自 Integrated Report 2026（十億位），其他與消除為集團減四分部。")

# ---------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格）：FY2026E～FY2032E；永續價值＝〔NOPAT−租賃利息×(1−稅率)〕(FY2033)×(1−g÷RONIC)÷(WACC−g)（IFRS 16 的營業利益不含租賃利息，租賃負債又不列債務，故在終值扣除）；期中折現。現金流自資產負債表日（2026-09-30）起算：FY2026 只計全年 FCFF 減前三季已實現 FCFF（同口徑：前三季 NOPAT＋折舊攤銷−資本支出−租賃−營運資金流出−併購，In 頁 m9_*；前三季營運資金流出 19,575，第四季回流比例 wc_q4r 基準 100%）；折現到股價基準日；三情境各算一次。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄）。年度起訖日：FY(y)＝y-01-01～y-12-31。租賃：FCFF 扣租賃付款（本金＋利息），租賃負債不列債務。銀座大樓出售價款（第一季）已在 9-30 現金內，不進 FCFF。"
DR = {}
KEYS = ["start", "end", "fcff", "ytd", "frac", "t", "df", "pv"]
KLAB = ["年度起日", "年度迄日", "FCFF（全年）", "資產負債表日前已實現 FCFF（與 FCFF 同口徑：前三季 NOPAT〔(IFRS 營業利益−一次性利得)×(1−稅率)〕＋折舊攤銷〔淨營收×dep_r＋收購攤銷×1.5〕−資本支出−租賃付款−營運資金流出−併購；不用營業現金流，因其已扣已付利息與實付稅金；只在資產負債表日落在該年度內時）", "計入比例（資產負債表日之後；只用於折現時點與跨年判斷）", "折現時點（年；自股價基準日到期中）", "折現因子", "現值"]
for si, s in enumerate("ABC"):
    r0 = 4 + si * 11
    DR[s] = {k: r0 + 1 + i for i, k in enumerate(KEYS)}
    Dp.cell(r0, 1, f"情境 {s}").font = BOLD
    for y in FC:
        Dp[f"{YC[y]}{r0}"] = y + "E"
    for k, lab in zip(KEYS, KLAB): Dp.cell(DR[s][k], 1, f"情境 {s}｜{lab}")
    for y in FC:
        c = YC[y]; yy = int(y[2:])
        Dp[f"{c}{DR[s]['start']}"] = f"=DATE({yy},1,1)"; Dp[f"{c}{DR[s]['end']}"] = f"=DATE({yy},12,31)"
        for k in ("start", "end"): Dp[f"{c}{DR[s][k]}"].number_format = "yyyy-mm-dd"
        Dp[f"{c}{DR[s]['fcff']}"] = f"=PL!{c}{PR[s]['fcff']}"
        st, en = f"{c}{DR[s]['start']}", f"{c}{DR[s]['end']}"
        Dp[f"{c}{DR[s]['frac']}"] = f"=MAX(0,MIN(1,({en}-MAX({st}-1,{I('bs_date')}))/({en}-{st}+1)))"
        Dp[f"{c}{DR[s]['t']}"] = f"=MAX(0,((MAX({st},{I('bs_date')}+1)+{en})/2-{I('px_date')})/365)"
        Dp[f"{c}{DR[s]['ytd']}"] = f"=IF(AND({I('bs_date')}>={st},{I('bs_date')}<{en}),MAX(0,{I('m9_op')}-{I('h1_gain')})*(1-{I('tax')})+MIN(0,{I('m9_op')}-{I('h1_gain')})+{I('m9_nr')}*{I('dep_r')}+{I('am_h1')}*1.5-{I('m9_capex')}-{I('m9_lease')}-{I('m9_wc')}-{I('m9_acq')},0)"
        fr = f"{c}{DR[s]['frac']}"
        Dp[f"{c}{DR[s]['pv']}"] = f"=IF(AND({fr}>0,{fr}<1),{c}{DR[s]['fcff']}-{c}{DR[s]['ytd']},{c}{DR[s]['fcff']}*{fr})*{c}{DR[s]['df']}"
    Dp.cell(DR[s]["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；FY2032 年底）"); Dp[f"K{DR[s]['pv']+1}"] = f"=(K{DR[s]['end']}-{I('px_date')})/365"
    Dp.cell(DR[s]["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊攤銷−資本支出−租賃−營運資金增加−併購）−FCFF（應為 0）")
    for y in FC:
        c = YC[y]
        Dp[f"{c}{DR[s]['pv']+2}"] = f"=ROUND({c}{DR[s]['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['lease']}-PL!{c}{PR[s]['dwc']}-PL!{c}{PR[s]['acq']}),6)"
GATE = 4 + 3 * 11 + 1
Dp.cell(GATE, 1, "收支關卡：自由現金流扣稅後財務收支與股利（FY2026–FY2030 五年合計；JPY M；欄 B／C／D＝情境 A／B／C；FY2026 股利 0、FY2027 起 dps_f）")
for col, s in zip("BCD", "ABC"):
    Dp[f"{col}{GATE}"] = f"=SUM(PL!E{PR[s]['gate']}:I{PR[s]['gate']})"
Dp.cell(GATE + 1, 1, "檢查：收支關卡 B − 逐年加總（應為 0）"); Dp[f"B{GATE+1}"] = f"=ROUND(C{GATE}-(PL!E{PR['B']['gate']}+PL!F{PR['B']['gate']}+PL!G{PR['B']['gate']}+PL!H{PR['B']['gate']}+PL!I{PR['B']['gate']}),6)"
Dp.cell(GATE + 2, 1, "對照：FY2027–FY2030 四年合計（情境 B）"); Dp[f"B{GATE+2}"] = f"=SUM(PL!F{PR['B']['gate']}:I{PR['B']['gate']})"
Dp.cell(GATE + 3, 1, "終值自洽檢查（DCF 標準規格 v1.1.4；情境 B）").font = BOLD
TVC = GATE + 4

RCR_REV27, RCR_OM27 = 5, 6
# ---------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "valr", "gate", "rec", "tp_ref", "sp1", "wh", "b_un", "de_now", "beta_l", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "ndebt", "nciv", "nci_r", "assocv", "inveqv", "pensv", "putv", "netcash", "oncfav", "sh_dil", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "ttm_rev", "mult", "ev_c", "comp12", "ref1",
         "sp8", "g3h", "g3_dcf", "g3_ev", "g3_rate", "g3_rev", "g3_om", "g3_flag", "sp7", "gaph", "gap", "gap_t", "gap_m", "gap_sbc", "gap_lev", "ownh", "own_ev", "own_mult", "own_ps", "own_ratio", "rerate", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "stale_rf",
         "sp10", "psh", "ps1", "ps2", "ps3", "ps4", "ps_med", "ps_n", "ps_note",
         "sp9", "sbch", "sbc_pv", "sbc_tv", "sbc_ev", "sbc_vps", "sbc_dcf12", "sbc_cmp", "sbc_w", "sbc_note", "sp11", "cm_be", "sp12", "evh", "ev1", "ev2", "ev3", "ev4", "ev_med", "ev_own", "ev_comp", "ev_tp"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 股數）加權；目標價為 12 個月後（股價基準日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "同業 4 家（Omnicom、Publicis、WPP、Havas；名單在看結果前依「全球上市廣告控股公司」定好，少於 8 家，不做迴歸；博報堂 DY 2433.T 不在收盤檔，未列）；P/S 分母皆為毛額營收，各家毛額對淨營收的差距不同（電通營收約為淨營收 1.2 倍），口徑只近似可比。rel_mult：" + RM_TXT + "（承重輸入，見 In 頁 cm_adj；評等分界見本頁「評等分界」列）。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


wr = lambda s: I("tp_w" + s)
vrow("px", "現價（JPY）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
vrow("dcf_tp", "DCF 目標價（情境加權；JPY）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P/S 主腿；情境加權；JPY）", f"={wr('A')}*C{VR['comp12']}+{wr('B')}*D{VR['comp12']}+{wr('C')}*E{VR['comp12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；JPY）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
tier = lambda u: f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'
vrow("valr", "估值評等（DCF 與 Comparable 加權，只看上檔空間）", "=" + tier(f"B{VR['up']}"))
vrow("gate", "入不敷出判定用：基準情境 FY2026–FY2030 收支合計（JPY M）", f"=DCF!C{GATE}")
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate"]}<0,OR(B{VR["valr"]}="買進",B{VR["valr"]}="強力買進")),"收支不足",B{VR["valr"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
_un = ",".join(f"{I('b_' + k)}/(1+(1-{I('tx_peer')})*{I('de_' + k)})" for k in ("omc", "pub", "wpp", "hav"))
vrow("b_un", "四家同業去槓桿 β 中位（β÷(1＋(1−稅率)×負債÷市值)）", f"=MEDIAN({_un})")
vrow("de_now", "本公司負債 ÷ 市值（不含租賃）", f"=B{VR['dmkt']}/B{VR['emkt']}")
vrow("beta_l", "採用 β（(0.67×去槓桿中位＋0.33＋平移)×(1＋(1−稅率)×本公司負債÷市值)；beta_src＝0 為本公司實測、2 為同業原始中位）",
     f"=IF({I('beta_src')}=1,(0.67*B{VR['b_un']}+0.33+{I('beta_adj')})*(1+(1-{I('tax')})*B{VR['de_now']}),IF({I('beta_src')}=0,0.67*{I('beta_raw')}+0.33,0.67*{I('beta_peer')}+0.33))")
vrow("ke", "股權成本 ke（rf＋採用 β×ERP）", f"={I('rf')}+B{VR['beta_l']}*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（JPY M；評價股數 × 現價）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "金融負債（JPY M；不含租賃）", f"={I('debt')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}+{I('wacc_adj')}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（2026-09-30 資產負債表；JPY M；金融負債為公司債與借款，不含租賃負債〔FCFF 已扣租賃付款〕；加權益法投資〔9-30 帳面〕；FY2025、FY2026 無股利；非控制權益占淨利約 11–12%〔主要為電通綜研〕，帳面 59,862 明顯低於其分得的價值，改按比例扣除）").font = BOLD
vrow("cashx", "現金及約當現金", f"={I('cash')}")
vrow("ndebt", "金融負債", f"={I('debt')}")
vrow("nciv", "非控制權益（帳面；只作對照，估值改按 nci_pct 比例扣除）", f"={I('nci')}")
vrow("nci_r", "非控制權益分走的價值比例（＝非控制權益占淨利 nci_pct；只乘 DCF 的股權價值；同業市值本來就不含非控制權益）", f"={I('nci_pct')}")
vrow("assocv", "加：權益法投資帳面值（權益法損益不在 FCFF 內）", f"={I('assoc_bs')}")
vrow("inveqv", "加：非營業股票投資（帳面）", f"={I('inv_eq')}")
vrow("pensv", "減：退休福利負債", f"={I('pens')}")
vrow("putv", "減：股票買取義務", f"={I('putl')}")
vrow("netcash", "淨現金加權益投資、減類債（負值＝淨債務；非控制權益另按比例扣）", f"=B{VR['cashx']}-B{VR['ndebt']}+B{VR['assocv']}+B{VR['inveqv']}-B{VR['pensv']}-B{VR['putv']}")
vrow("oncfav", "對照（不計入）：其他非流動金融資產（JPY M；含上市與未上市股票、押金等）；C 欄＝若計入，評價日每股價值增加（JPY）", f"={I('oncfa')}", f"=B{VR['oncfav']}*(1-B{VR['nci_r']})/B{VR['sh']}")
vrow("sh_dil", "稀釋股（股票報酬計畫；M）", f"={I('sh_dil')}")
vrow("sh", "評價股數（M；流通＋稀釋股）", f"={I('sh_basic')}+B{VR['sh_dil']}")
vrow("dps", "期間股利（JPY/股；持有期間）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
for si, s in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!E{pvr}:K{pvr})"
    # 終值基礎＝NOPAT − 租賃利息×(1−稅率)：IFRS 16 下營業利益不含租賃利息，而租賃負債不列債務，須在終值扣除
    V[f"{col}{VR['tvpv']}"] = f"=(PL!K{PR[s]['nopat']}-PL!K{PR[s]['lease']}*{I('li_pct')}*(1-{I('tax')}))*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{pvr+1}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"=({col}{VR['ev']}+$B${VR['netcash']})*(1-$B${VR['nci_r']})"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    w = f"MIN(1,(DCF!$E${DR[s]['end']}-{I('px_date')})/365)"
    V[f"{col}{VR['ttm_rev']}"] = f"={w}*PL!E{PR[s]['rev']}+(1-{w})*PL!F{PR[s]['rev']}"
    V[f"{col}{VR['mult']}"] = f"=$B${VR['ps_med']}*{I('cm_adj')}"
    V[f"{col}{VR['ev_c']}"] = f"={col}{VR['ttm_rev']}*{col}{VR['mult']}"
    V[f"{col}{VR['comp12']}"] = f"={col}{VR['ev_c']}/{I('sh_basic')}"
    V[f"{col}{VR['ref1']}"] = f"={col}{VR['ttm_rev']}*$B${VR['ps_med']}*$B${VR['own_ratio']}/{I('sh_basic')}"
    V[f"{col}{VR['wb']}"] = f"={I('w_dcf')}*{col}{VR['dcf12']}+(1-{I('w_dcf')})*{col}{VR['comp12']}"
    V[f"{col}{VR['wc']}"] = f"={col}{VR['wb']}/$B${VR['px']}-1"
vrow("pvx", "明確期 FCFF 現值（JPY M）"); vrow("tvpv", "永續價值現值（JPY M）"); vrow("ev", "企業價值 EV（JPY M）"); vrow("eq", "歸屬母公司股權價值（(EV＋淨現金)×(1−非控制權益比例)；JPY M）")
vrow("vps0", "每股價值（評價日；JPY）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；JPY）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標日 TTM 營收 ÷ 股數）").font = BOLD
vrow("ttm_rev", "目標日 TTM 營收（JPY M；FY2026 與 FY2027 依目標日窗口加權）"); vrow("mult", "套用 P/S（同業中位 P/S × rel_mult〔cm_adj，本公司歷史讀數〕）"); vrow("ev_c", "Comparable 歸屬母公司股權價值（P/S × 目標日 TTM 營收；同業市值已不含非控制權益，不再扣；JPY M）"); vrow("comp12", "Comparable 情境目標價（P/S 主腿；JPY；股權價值÷流通股數）")
vrow("ref1", "對照（不進加權）：同業中位 P/S × 本公司現行 P/S 相對值（JPY）")
V.cell(VR["gaph"], 1, "DCF 與 Comparable 落差分解（情境 B；每股 JPY；公式組成）").font = BOLD
vrow("gap", "落差：DCF 情境 B 目標價 − Comparable 情境 B 目標價", f"=D{VR['dcf12']}-D{VR['comp12']}")
vrow("gap_t", "其中時點：DCF 自評價日滾到 12 個月後（每股價值×ke−股利）", f"=D{VR['dcf12']}-D{VR['vps0']}")
vrow("gap_m", "其中倍數：評價日 DCF 每股價值 − Comparable 目標價（DCF 隱含的 P/S 對同業 P/S × rel_mult）", f"=D{VR['vps0']}-D{VR['comp12']}")
vrow("gap_sbc", "其中股票薪酬：兩法皆以已扣股票薪酬的營業利益為基礎", 0)
vrow("gap_lev", "其中槓桿：DCF 為企業價值加淨現金；P/S 為股權口徑（同業 P/S 已含各自槓桿）", 0)
V.cell(VR["ownh"], 1, "本公司現行倍數 ÷ 同業中位數與隱含重估（原則第 47 條）").font = BOLD
vrow("own_ev", "電通現行企業價值（現價 × 評價股數 ÷(1−非控制權益比例) ＋ 金融負債 − 現金 − 權益法投資；JPY M）", f"=B{VR['emkt']}/(1-B{VR['nci_r']})+B{VR['dmkt']}-B{VR['cashx']}-B{VR['assocv']}")
vrow("own_mult", "電通現行 EV ÷ FY2026E EBITA（情境 B）", f"=B{VR['own_ev']}/PL!E{PR['B']['ebita']}")
vrow("own_ps", "電通現行 P/S（%s；市值 ÷ TTM 營收至 2026-09-30；股數 259.586M）" % PPF, OWN_PS)
vrow("own_ratio", "現行 P/S ÷ 同業中位 P/S（兩邊都是市值 ÷ 合併營收，市值已不含非控制權益；與歷史相對倍數序列同口徑）", f"=B{VR['own_ps']}/B{VR['ps_med']}")
vrow("rerate", "若相對倍數由現行值回到 rel_mult 基準的隱含股價變動", f"={I('cm_adj')}/B{VR['own_ratio']}-1")
V.cell(VR["g3h"], 1, "合理性關卡（工作單 G3 第 3 條；發布前必查）").font = BOLD
vrow("g3_dcf", "DCF 目標價 ÷ 現價（小於 0.25 或大於 4 觸發）", f"=B{VR['dcf_tp']}/B{VR['px']}")
vrow("g3_ev", "三情境企業價值最小值（JPY M；負值觸發）", f"=MIN(C{VR['ev']}:E{VR['ev']})")
vrow("g3_rate", "估值評等為強力買進或強力放空（1＝觸發）", f'=IF(OR(B{VR["valr"]}="強力買進",B{VR["valr"]}="強力放空"),1,0)')
vrow("g3_rev", "FY2026 淨營收（情境 B）對指引差距（超過 10% 觸發）", f"=ABS(Recon!B{RCR_REV27}/AVERAGE(Recon!C{RCR_REV27}:D{RCR_REV27})-1)")
vrow("g3_om", "FY2026 調整後營業利益率（淨營收口徑）對指引差距（相對值，超過 10% 觸發）", f"=ABS(Recon!B{RCR_OM27}/AVERAGE(Recon!C{RCR_OM27}:D{RCR_OM27})-1)")
vrow("g3_flag", "合理性關卡是否觸發（1＝觸發）", f"=IF(OR(B{VR['g3_dcf']}<0.25,B{VR['g3_dcf']}>4,B{VR['g3_ev']}<0,B{VR['g3_rate']}=1,B{VR['g3_rev']}>0.1,B{VR['g3_om']}>0.1),1,0)")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", None, f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；JPY）"); vrow("wc", "各情境上檔空間")
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ROUND(ABS({wr('A')}*C{VR['wb']}+{wr('B')}*D{VR['wb']}+{wr('C')}*E{VR['wb']}-B{VR['tp']}),6)")
V.cell(VR["stale_rf"], 1, "rf 基準日與現價日相差（交易日；超過 2 個交易日標逾期）")
V[f"B{VR['stale_rf']}"] = f"=NETWORKDAYS(MIN({I('rf_date')},{I('px_date')}),MAX({I('rf_date')},{I('px_date')}))-1"
V[f"C{VR['stale_rf']}"] = f'=IF(B{VR["stale_rf"]}>2,"逾期","未逾期")'
V.cell(VR["psh"], 1, "同業 P/S（G14：software_ai/data/relmult_hist/out/%s；價格日 %s；市值＝收盤×股數，P/S＝市值÷TTM 毛額營收，各幣別自身口徑）" % (PPF, PP["as_of"])).font = BOLD
_STALE = {x.split("(")[0]: x.split("(")[1].rstrip(")") for x in PPC["stale"]}
_NAMES = {"OMC": "Omnicom（OMC；美元；含 IPG 2025-11-26 起）", "PUB": "Publicis（PUB.PA；歐元）", "WPP_L": "WPP（倫敦普通股 WPP.L；便士）", "HAVAS": "Havas（HAVAS.AS；歐元）"}
for i, tk in enumerate(PPC["peers"]):
    rw = VR[f"ps{i+1}"]
    _d = datetime.date.fromisoformat(_STALE.get(tk, PP["as_of"]))
    V.cell(rw, 1, _NAMES[tk]); V.cell(rw, 2, PPC["peers"][tk]).font = BLUE; V.cell(rw, 3, _d).number_format = "yyyy-mm-dd"; V.cell(rw, 4, "%s（價格＝%s 收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；Derived）" % (PPF, PXF, PX.DATE))
    V.cell(rw, 5, f'=IF(NETWORKDAYS(MIN(C{rw},{I("px_date")}),MAX(C{rw},{I("px_date")}))-1>2,"逾期","")')
vrow("ps_med", "同業中位數 P/S（現價日同業 P/S；Sens 對照案可切換為資料庫最近一季中位）", f"=IF({I('ps_use_db')}=1,{I('ps_med_db')},MEDIAN(B{VR['ps1']}:B{VR['ps4']}))")
vrow("ps_n", "家數", f"=COUNT(B{VR['ps1']}:B{VR['ps4']})")
V.cell(VR["ps_note"], 1, "G14：同業 P/S 取 %s 現價日（逾期家數 %d／%d）；資料庫最近一季（%s）同業中位 %.2f（%d 家），現價日中位相對它 %+.1f%%。WPP 擇倫敦普通股（便士）並把 TTM 營收換成便士。電通自身 P/S %.4f（股數改用公司半期報告 259.586M、前三季營收用精確值）。rel_mult 用本公司 10 個半年點中位（方法 %s；規格退路值 1.00 只作對照）。未納入：博報堂 DY（2433.T，收盤檔無代號）、Stagwell、S4 Capital（收盤檔無代號）、Interpublic（已併入 Omnicom）。" % (
    PP["as_of"], PPC["n_stale"], PPC["n_listed"], PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["median"], PPC["db_last_quarter"]["n_peers"], PPC["change_vs_db"] * 100, OWN_PS, RM_METHOD))

V.cell(VR["sbch"], 1, "股票薪酬加回 DCF 對照讀數（G5 第 3 條；只作對照，不進加權目標價；FCFF 與永續價值的營業利潤基礎各加回股票薪酬＝營收 × 股票薪酬占營收）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbch']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s_]["pv"]
    terms_ = "+".join(f"PL!{YC[y]}{PR[s_]['rev']}*DCF!{YC[y]}{DR[s_]['frac']}*DCF!{YC[y]}{DR[s_]['df']}" for y in FC)
    V[f"{col}{VR['sbc_pv']}"] = f"={I('sbc_pct')}*({terms_})"
    V[f"{col}{VR['sbc_tv']}"] = f"={I('sbc_pct')}*PL!K{PR[s_]['rev']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{pvr+1}"
    V[f"{col}{VR['sbc_ev']}"] = f"={col}{VR['ev']}+{col}{VR['sbc_pv']}+{col}{VR['sbc_tv']}"
    V[f"{col}{VR['sbc_vps']}"] = f"=({col}{VR['sbc_ev']}+$B${VR['netcash']})*(1-$B${VR['nci_r']})/$B${VR['sh']}"
    V[f"{col}{VR['sbc_dcf12']}"] = f"={col}{VR['sbc_vps']}*(1+$B${VR['ke']})-$B${VR['dps']}"
vrow("sbc_pv", "加回股票薪酬：明確期現值（JPY M）"); vrow("sbc_tv", "加回股票薪酬：永續價值現值（JPY M）"); vrow("sbc_ev", "企業價值（股票薪酬加回；JPY M）")
vrow("sbc_vps", "每股價值（股票薪酬加回；評價日；JPY）")
vrow("sbc_dcf12", "DCF（股票薪酬加回）情境目標價（JPY；12 個月後）", f"={wr('A')}*C{VR['sbc_dcf12']}+{wr('B')}*D{VR['sbc_dcf12']}+{wr('C')}*E{VR['sbc_dcf12']}")
vrow("sbc_cmp", "對照：DCF（股票薪酬加回；情境加權）相對標準 DCF 目標價的差距", f"=B{VR['sbc_dcf12']}/B{VR['dcf_tp']}-1")
vrow("sbc_w", "對照：若 DCF 改用加回讀數，加權目標價（JPY）與上檔空間", f"={I('w_dcf')}*B{VR['sbc_dcf12']}+(1-{I('w_dcf')})*B{VR['comp_tp']}", f"=B{VR['sbc_w']}/B{VR['px']}-1")
vrow("cm_be", "評等分界：加權上檔達 +25%（買進）所需的 Comparable 倍數調整係數 cm_adj（其他輸入不變；Comparable 對 cm_adj 為線性）",
     f"=((1.25*B{VR['px']}-{I('w_dcf')}*B{VR['dcf_tp']})/(1-{I('w_dcf')})*{I('sh_basic')})/(B{VR['ps_med']}*({wr('A')}*C{VR['ttm_rev']}+{wr('B')}*D{VR['ttm_rev']}+{wr('C')}*E{VR['ttm_rev']}))")
V.cell(VR["sbc_note"], 1, "標準 DCF 把股票薪酬當費用（營業利益已扣）；加回讀數未計入加回後的稀釋，因此高估，只作與標準讀數對照；不進加權目標價、不改評等。電通 FY2025 股份基礎給付費用 1,532 百萬日圓（占營收 0.11%，有價證券報告書），兩讀數差距小。")

V.cell(VR["evh"], 1, "企業價值口徑對照（不進加權）：同業 EV/S＝P/S＋淨負債÷近四季營收").font = BOLD
for i_, (k_, n_) in enumerate((("omc", "Omnicom"), ("pub", "Publicis"), ("wpp", "WPP"), ("hav", "Havas")), 1):
    vrow(f"ev{i_}", f"{n_} EV/S", f"=B{VR['ps' + str(i_)]}+{I('nds_' + k_)}")
vrow("ev_med", "同業中位 EV/S", f"=MEDIAN(B{VR['ev1']}:B{VR['ev4']})")
vrow("ev_own", "本公司現行 EV/S（市值＋金融負債−現金，÷近四季營收）與相對同業中位", f"=B{VR['own_ps']}*(1+(B{VR['ndebt']}-B{VR['cashx']})/({I('px')}*{I('sh_basic')}))", f"=B{VR['ev_own']}/B{VR['ev_med']}")
vrow("ev_comp", "若同業腿改用 EV/S：情境 B 目標價（(營收×EV/S×rel_mult＋淨現金)×(1−非控制權益比例)÷流通股數）", f"=(D{VR['ttm_rev']}*B{VR['ev_med']}*{I('cm_adj')}+B{VR['netcash']})*(1-B{VR['nci_r']})/{I('sh_basic')}")
vrow("ev_tp", "若同業腿改用 EV/S：加權目標價（情境 B 同業腿近似）與上檔", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['ev_comp']}", f"=B{VR['ev_tp']}/B{VR['px']}-1")

for s in "ABC":
    for y in FC:
        c = YC[y]
        Dp[f"{c}{DR[s]['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{DR[s]['t']}"
tv_rows = [("終值隱含 EV／FY2032 NOPAT（扣稅後租賃利息；倍）", f"=Val!D{VR['tvpv']}*(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1}/(PL!K{PR['B']['nopat']}-PL!K{PR['B']['lease']}*{I('li_pct')}*(1-{I('tax')}))"),
           ("規格公式值 (1+g)×(1−g÷RONIC)÷(WACC−g)（倍）", f"=(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})"),
           ("檢查：兩者之差（應為 0）", f"=ROUND(B{TVC}-B{TVC+1},6)"),
           ("終值隱含 FY2033 再投資率（g÷RONIC）", f"=Val!B{VR['g']}/Val!B{VR['ronic']}"),
           ("FY2032 FCFF ÷ NOPAT（明確期最後一年；延伸期終點再投資對照）", f"=PL!K{PR['B']['fcff']}/PL!K{PR['B']['nopat']}"),
           ("永續價值占 EV（情境 B）", f"=Val!D{VR['tvsh']}")]
for i, (lab, f) in enumerate(tv_rows):
    Dp.cell(TVC + i, 1, lab); Dp.cell(TVC + i, 2, f)
TV_END = TVC + len(tv_rows) - 1
YTD_OLD = TV_END + 2
Dp.cell(YTD_OLD, 1, "對照（不進 DCF）：前三季已實現現金流的舊算法（營業現金流−資本支出−租賃本金〔付款×(1−利息比例)〕−併購；營業現金流已扣已付利息與實付稅金，與 FCFF 口徑不同）；C 欄＝同口徑 FCFF（情境 B，上方 DCF 頁 E 欄）")
Dp.cell(YTD_OLD, 2, f"={I('m9_ocf')}-{I('m9_capex')}-{I('m9_lease')}*(1-{I('li_pct')})-{I('m9_acq')}"); Dp.cell(YTD_OLD, 3, f"=E{DR['B']['ytd']}")

# ---------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；主導變數的整本重算反解在 Recon 第 4 節。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。營業利益率以營收為分母（IFRS 營業利益；營收約為淨營收 1.2 倍）。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；JPY）"), ("px", "現價（JPY）"), ("gap", "現價與 DCF 每股價值之差（換算為含非控制權益的股權價值；JPY M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（JPY M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032E 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"), ("m_fy26", "情境 B FY2026E 營業利益率（扣除一次性利得）"),
           ("ev0", "情境 B 企業價值（JPY M）"), ("ev_imp", "現價隱含的企業價值（JPY M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B）"),
           ("mult_imp", "現價隱含的 P/S（目標日 TTM 營收；情境 B）"), ("mult_peer", "同業中位數 P/S"), ("ps", "說明：P/S 為股權口徑")]
for i, (k, lab) in enumerate(rv_rows): RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}/(1-Val!B{VR['nci_r']})"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in FC)
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!K{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{STR['營業利益率']}"
RD[f"B{RV['m_fy26']}"] = f"=(PL!E{b_['ebit']}-PL!E{b_['gain']})/PL!E{b_['rev']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}/(1-Val!B{VR['nci_r']})-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=B{RV['px']}*{I('sh_basic')}/Val!D{VR['ttm_rev']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['ps_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party；找不到者寫「未找到」）。電通給淨營收、有機成長、調整後營業利益與利益率指引（2026-11-16 第三季更新）；說明欄的數字由公式組字。"
RCR = {}
rec_rows = [
 ("h1", "1. FY2026（情境 B）", None),
 ("g27", "淨營收報告成長率（本模型；指引欄＝公司淨營收指引對 FY2025）", (f"=PL!E{b_['nr']}/{QH('nr','FY2025')}-1", f"={I('gd_nr')}/{QH('nr','FY2025')}-1", f"={I('gd_nr')}/{QH('nr','FY2025')}-1", "未找到", "")),
 ("rev27", "淨營收（JPY M；指引欄＝公司指引 1.2302 兆圓）", (f"=PL!E{b_['nr']}", f"={I('gd_nr')}", f"={I('gd_nr')}", "未找到", "")),
 ("om27", "調整後營業利益率（淨營收口徑）", (f"=PL!E{OMR}", f"={I('gd_opu')}/{I('gd_nr')}", f"={I('gd_opu')}/{I('gd_nr')}", "未找到", "")),
 ("opu27", "調整後營業利益（JPY M）", (f"=PL!E{b_['om']}", f"={I('gd_opu')}", f"={I('gd_opu')}", "未找到", "")),
 ("eps27", "IFRS 稀釋 EPS（JPY）", (f"=PL!E{STR['EPS（IFRS 稀釋，日圓）']}", None, None, f"={I('cons_eps26')}", "共識 321.29 為 StockAnalysis 預測頁平均（2026-09-11，Q3 決算前），多為調整後口徑；公司調整後基本 EPS 指引 328.21；本模型為 IFRS（含銀座大樓出售利益）")),
 ("capex27", "資本支出（JPY M）", (f"=PL!E{b_['capex']}", f"={I('m9_capex')}", None, "未找到", "指引低欄為前三季實績")),
 ("h2", "2. FY2027–FY2028（情境 B；第 12–13 列為 FY2028，與公司中期目標同期比較）", None),
 ("nr28", "淨營收（JPY M）", (f"=PL!F{b_['nr']}", None, None, "未找到", "公司中期計畫目標：FY2028 有機成長 2–3%、營業利益率 16%（Interested-party）；FY2027 未給數字")),
 ("g28", "FY2028 淨營收年增率（本模型 FY2028 對 FY2027）", (f"=PL!G{b_['nr']}/PL!F{b_['nr']}-1", 0.02, 0.03, "未找到", "指引欄為公司 FY2028 有機成長目標 2–3%（中期計畫，Interested-party；同期比較；本模型為報告成長，含 AI 淨效果）")),
 ("om28", "FY2028 調整後營業利益率（淨營收口徑）", (f"=PL!G{OMR}", None, 0.16, "未找到", "高欄為公司 FY2028 利益率目標 16%（中期計畫，Interested-party；同期比較；本模型國際重組只取目標一半）")),
 ("h3", "3. 賣方目標價（Interested-party）", None),
 ("tp1", "賣方平均目標價（JPY；本模型欄為加權目標價）", ("=Val!B%d" % VR["tp"], None, None, f"={I('cons_tp')}", "StockAnalysis 預測頁：9 家平均 3,620、中位 3,600、低 3,000、高 4,000，共識評等 Hold（2026-09-11；S&P Global；Q3 決算前）；個別賣方目標價未逐家列")),
]
r = 3
for k, lab, spec in rec_rows:
    RCR[k] = r; Rc.cell(r, 1, lab)
    if spec is None:
        Rc.cell(r, 1).font = BOLD
        for j, h in enumerate(["本模型", "指引低", "指引高", "共識", "說明"], 2): Rc.cell(r, j, h).font = BOLD
    else:
        for j, v in enumerate(spec, 2):
            if v is not None and v != "": Rc.cell(r, j, v)
    r += 1
Rc[f"F{RCR['g27']}"] = (f'="本模型 FY2026 淨營收報告成長 "&TEXT(B{RCR["g27"]},"0.0%")&"（第四季日本 "&TEXT({I("g4_jp")},"+0%;-0%")&"、Americas "&TEXT({I("g4_am")},"+0%;-0%")&"、EMEA "&TEXT({I("g4_em")},"+0%;-0%")&"、APAC "&TEXT({I("g4_ap")},"+0%;-0%")&"，含匯率）；公司淨營收指引對 FY2025 為 "&TEXT(C{RCR["g27"]},"0.0%")&"；有機成長指引約 −1%。"')
Rc[f"F{RCR['rev27']}"] = (f'="本模型 "&TEXT(B{RCR["rev27"]},"#,##0")&"；公司指引 "&TEXT(C{RCR["rev27"]},"#,##0")&"（差 "&TEXT(B{RCR["rev27"]}/C{RCR["rev27"]}-1,"+0.0%;-0.0%")&"）。第三季淨營收低於預期、指引已下修有機成長但未下修淨營收金額（匯率順風）。"')
Rc[f"F{RCR['om27']}"] = (f'="本模型 FY2026 調整後營業利益率 "&TEXT(B{RCR["om27"]},"0.0%")&"；公司指引「13% 區間」（166.3bn ÷ 1,230.2bn＝"&TEXT(C{RCR["om27"]},"0.0%")&"）。"')
Rc[f"F{RCR['opu27']}"] = (f'="本模型 "&TEXT(B{RCR["opu27"]},"#,##0")&"，對公司指引 166,300 差 "&TEXT(B{RCR["opu27"]}/C{RCR["opu27"]}-1,"+0.0%;-0.0%")&"：第四季分部利益率假設比 FY2025 分部利益率加季節性低 "&TEXT(-{I("om_q4d")},"0.0%")&"（第三季利益率年減 4.5 點）。"')
assert RCR["rev27"] == RCR_REV27 and RCR["om27"] == RCR_OM27
r += 1
Rc.cell(r, 1, "4. 反解（整本重算）：支持現價所需的主導變數值（原則第 4 條）").font = BOLD
RC_REV = r + 1
revs = json.load(open(REVS, encoding="utf-8")) if REVS and os.path.exists(REVS) else None
Rc.cell(RC_REV, 1, "主導變數（Sens 頁 AI 命題與營運參數中對加權目標價影響最大者）")
Rc.cell(RC_REV + 1, 1, "基準值"); Rc.cell(RC_REV + 2, 1, "支持現價所需值（整本重算二分／割線法；加權目標價＝現價）"); Rc.cell(RC_REV + 3, 1, "說明")
if revs:
    Rc.cell(RC_REV, 2, revs["label"]); Rc.cell(RC_REV + 1, 2, revs["base"]); Rc.cell(RC_REV + 2, 2, revs["solved"]); Rc.cell(RC_REV + 3, 2, revs["note"])
else:
    Rc.cell(RC_REV, 2, "未解（尚未跑反解）")
r = RC_REV + 5
Rc.cell(r, 1, "5. 口徑與未找到").font = BOLD
Rc.cell(r + 1, 1, "同業 P/S 取自 %s（現價日 %s；逾期 %d 家）；分母為各家毛額營收；電通自身 P/S 用公司股數 259.586M 與精確前三季營收；歷史相對倍數：%s。" % (PPF, PP["as_of"], PPC["n_stale"], RM_TXT))
Rc.cell(r + 2, 1, "2026 第三季（截至 2026-09-30）已滾入：資產負債表日 2026-09-30（現金、公司債與借款、非控制權益、權益法投資、股數）；DCF 的 FY2026 只計全年 FCFF 減前三季已實現。前三季損益、分部、現金流與全年指引取自公司決算短信原檔；第三季單季有機成長與說明會內容取自 BigGo Finance、medianews4u、MediaPost 報導。")
Rc.cell(r + 3, 1, "國際事業：2025 年起評估出售（strategic alternatives），2026-02 公告的重組進度與 2026-09 中期計畫更新均未提出售，改為自行整頓（2026 年減 70–80 個法人、FY2028 前再考慮減 50–80 個、FY2027 不再有虧損市場、成本減 500 億圓以上）；EMEA 部分待售業務帳面僅 3,451（6-30）。未找到：分部人事費、AI 相關營收金額、員工計費工時、大客戶流失金額、電通綜研公開收購價與市價口徑非控制權益、IFRS EPS 共識（只有調整後）；詳見 research_dentsu.md。")
RC_END = r + 3
r = RC_END + 2
Rc.cell(r, 1, "6. 股票薪酬加回 DCF 讀數（G5 第 3 條；只作對照，不進加權目標價）").font = BOLD
RC_SBC = r + 1
Rc.cell(RC_SBC, 1, "DCF 目標價（標準：股票薪酬費用化；情境加權；JPY）"); Rc.cell(RC_SBC, 2, f"=Val!B{VR['dcf_tp']}")
Rc.cell(RC_SBC + 1, 1, "DCF 目標價（股票薪酬加回；情境加權；JPY）"); Rc.cell(RC_SBC + 1, 2, f"=Val!B{VR['sbc_dcf12']}")
Rc.cell(RC_SBC + 2, 1, "每股價值（評價日；情境 B；標準／股票薪酬加回；JPY）"); Rc.cell(RC_SBC + 2, 2, f"=Val!D{VR['vps0']}"); Rc.cell(RC_SBC + 2, 3, f"=Val!D{VR['sbc_vps']}")
Rc.cell(RC_SBC + 3, 1, "說明")
Rc.cell(RC_SBC + 3, 2, f'="股票薪酬加回使 DCF 目標價由 "&TEXT(B{RC_SBC},"#,##0")&" 升至 "&TEXT(B{RC_SBC+1},"#,##0")&" 圓（"&TEXT(Val!B{VR["sbc_cmp"]},"+0.0%")&"）；若改用加回讀數，加權目標價為 "&TEXT(Val!B{VR["sbc_w"]},"#,##0")&" 圓（上檔 "&TEXT(Val!C{VR["sbc_w"]},"+0.0%;-0.0%")&"）。只作對照，不進加權目標價。"')
RC_END2 = RC_SBC + 3

# ---------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列一次只動一個情境的值（區間以相鄰情境為界）；情境權重不列。"
Se["A2"] = "token 價格高案（cps 高）只動成本一邊，標「上界」；另列價格與自動化量聯動、模型路由（改用便宜模型）的組合案（原則第 44 條），以及 rel_mult 的對照案（PS 參考讀數、本公司現行 P/S 相對值），與同業 P/S 改用資料庫最近一季中位的案、β 改用同業類比的案。群組 IF_HoldEcon 不適用。"
fp = hashlib.sha256(json.dumps([(k, str(wb["In"].cell(IR[k], 5).value)) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
BUILD_ID = f"{SLUG}-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS and os.path.exists(SENS) else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（日圓）", "投資建議"], 1): Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
SE_BBE = None
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）不列；he_*（Tokenomics 持有成本）不適用：電通不持有算力。")
    if sens.get("beta_be"):
        bbe = sens["beta_be"]
        Se.cell(rr + 3, 1, "β 評等分界（整本重算割線法）：加權上檔恰為 +25%（買進／中立分界）與 +50%（買進／強力買進分界）所需的採用 β；其他輸入維持基準").font = BOLD
        Se.cell(rr + 4, 1, "採用 β（降為中立的分界，上檔 +25%）"); Se.cell(rr + 4, 4, bbe["b25"]); Se.cell(rr + 4, 5, bbe["w25"])
        Se.cell(rr + 5, 1, "採用 β（升為強力買進的分界，上檔 +50%）"); Se.cell(rr + 5, 4, bbe["b50"]); Se.cell(rr + 5, 5, bbe["w50"])
        Se.cell(rr + 6, 1, "說明：D 欄為 β，E 欄為該 β 下的 WACC")
        SE_BBE = rr + 4
SE_END = hdr_r + len(SE_ROWS)

# ---------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"; So.cell(2, 1, "項目"); So.cell(2, 2, "內容")
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskLen、IF_TaskTokFresh／Cached／Dec、IF_PriceFresh／Cached／Out_Terra／Sol／Astra、IF_TaskSucc_Terra／Sol／Astra（data/tokenomics_snapshot_v22.6.json）"),
            ("研究包", RES),
            ("公司公告", "FY2025 決算相關公告（2026-02-13：預測與實績差異、國際事業重組進度、股利）；2026 半期報告書（英文版）；Integrated Report 2026；中期經營計畫更新（2026-09-17）；FY2026 第三季決算短信（2026-11-16，TDnet 原檔；說明會內容經 BigGo Finance、medianews4u、MediaPost 轉載）；FY2025 有價證券報告書（第 177 期）"),
            ("季度報表", SAQ),
            ("同業", "Omnicom：SEC 10-Q 2026 Q3；Publicis：公司新聞稿；WPP：SEC 6-K 與 20-F；Havas：公司新聞稿（皆經 data/px/peer_fundamentals_%s.csv）" % PX.DATE),
            ("同業倍數", "同業 P/S：software_ai/data/relmult_hist/out/%s（價格日 %s）；同業 OMC、PUB、WPP_L、HAVAS（companies.d/dentsu.json）" % (PPF, PP["as_of"])),
            ("歷史相對倍數", "software_ai/data/relmult_hist/out/dentsu.json（產生日 %s；方法 %s；PS %d 點、PSG %d 點；季報公司，未達 12 點，用本公司歷史讀數，見 In 頁 cm_adj）" % (RM.get("generated", "—"), RM_METHOD, RM_VP.get("ps", 0), RM_VP.get("psg", 0))),
            ("市場資料", "software_ai/data/px/%s（DENTSU 收盤 %s；USDJPY %.2f）；日本 10 年期 rf 2.70%%（Trading Economics 2026-12-18，本模型自填）；Beta：四家同業（In 頁 b_*、de_*）；本公司實測只作對照；賣方共識：StockAnalysis 預測頁（2026-09-11）" % (PXF, PXS, FXC["rate"])),
            ("本版事前驗證", "未做")]
for i, (a, b2) in enumerate(src_rows, 3): So.cell(i, 1, a); So.cell(i, 2, b2)

# ---------------- README 頁
Rm = SH["README"]
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
sb = SR["B"]
Rm["A1"] = (f'="電通集團 個股模型 v{VER}｜市場輸入截止 {PXS}、財報最新年度 FY2025、最新季 2026 第三季（資產負債表日 "&TEXT({I("bs_date")},"yyyy-mm-dd")&"）｜成品日 {VDATE}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜Tokenomics {TK["source"]["version"]}｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
Rm["A3"] = (f'="命題：電通在廣告代理與行銷服務次產業中 AI 方向屬「侵蝕」：國際三分部（Americas、EMEA、APAC，FY2025 占淨營收 58%）按工時計價，AI 壓縮創意與媒體企劃工時，2026 年又流失大客戶；日本（42%、調整後營業利益過半）以媒體佣金為主、市占高。情境 B 在 FY2032 的 AI 淨效果（淨營收口徑）為 "&TEXT(Seg!K{sb["net"]}/1000,"#,##0")&" 十億圓（新服務 "&TEXT(Seg!K{sb["incr"]}/1000,"#,##0")&" − 定價侵蝕 "&TEXT(Seg!K{sb["eros"]}/1000,"#,##0")&" − 自製流失 "&TEXT(Seg!K{sb["dis"]}/1000,"#,##0")&" ＋ 日本淨增量 "&TEXT(Seg!K{sb["m_incr"]}/1000,"#,##0")&" − 推論成本 "&TEXT(Seg!K{sb["inf"]}/1000,"0.0")&"），調整後營業利益率 FY2026 "&TEXT(PL!E{OMR},"0.0%")&" → FY2028 "&TEXT(PL!G{OMR},"0.0%")&" → FY2032 "&TEXT(PL!K{OMR},"0.0%")&"。"')
Rm["A4"] = "命題的可證偽指標：日本有機成長能否回到正值（2026 第三季 −2.4%，首次轉負）、Americas 大客戶流失是否在 FY2027 止血（FY2026 指引 −5%～−6%）、國際三分部利益率能否隨重組回升（2026 前三季 Americas 19.6%、EMEA 9.0%、APAC −2.5%）、總部費用是否如計畫削減；任何一項偏離情境區間即須重估。"
Rm["A5"] = (f'="投資建議（在自動化、價格保留、新服務、客戶自製流失與日本 AI 淨效果五項落在情境 A 到 C 區間的基準假設下）："&{VB("rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 圓，上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"（現價 "&TEXT({VB("px")},"#,##0")&" 圓，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 圓；情境 B 落差 "&TEXT({VB("gap")},"+#,##0;-#,##0")&" 圓，其中時點 "&TEXT({VB("gap_t")},"+#,##0;-#,##0")&"、倍數 "&TEXT({VB("gap_m")},"+#,##0;-#,##0")&"、股票薪酬 0、槓桿 0；WACC "&TEXT({VB("wacc")},"0.0%")&"（β "&TEXT({VB("beta_l")},"0.00")&"：四家同業去槓桿後取中位、再依本公司負債比加回）。"')
Rm["A7"] = (f'="二、情境 B FY2026 淨營收 "&TEXT(PL!E{b["nr"]}/1000,"#,##0")&" 十億圓（公司指引 1,230）、調整後營業利益 "&TEXT(PL!E{b["om"]}/1000,"#,##0")&" 十億圓（指引 166）、利益率 "&TEXT(PL!E{OMR},"0.0%")&"；分部利益率日本 "&TEXT(Seg!E{sb["m_jp"]},"0.0%")&"、Americas "&TEXT(Seg!E{sb["m_am"]},"0.0%")&"、EMEA "&TEXT(Seg!E{sb["m_em"]},"0.0%")&"、APAC "&TEXT(Seg!E{sb["m_ap"]},"0.0%")&"。"')
Rm["A8"] = (f'="三、每任務推論成本（Tokenomics Sol 層級）"&TEXT(Seg!E{sb["cps"]},"#,##0")&" 圓，FY2032 推論成本僅占淨營收 "&TEXT(Seg!K{sb["inf"]}/Seg!K{sb["nr"]},"0.00%")&"；AI 對電通的影響在國際按工時計費業務的定價與流失，不在推論成本。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率（營收口徑）"&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"；FY2026 扣除一次性利得為 "&TEXT(RevDCF!B{RV["m_fy26"]},"0.0%")&"）；現行 P/S "&TEXT({VB("own_ps")},"0.00")&" 倍，為同業中位數 "&TEXT({VB("ps_med")},"0.00")&" 倍的 "&TEXT({VB("own_ratio")},"0.00")&" 倍（同業比較用本公司 5 年中位 "&TEXT({I("cm_adj")},"0.00")&"）；現行 EV／FY2026E EBITA "&TEXT({VB("own_mult")},"0.0")&" 倍；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、情境 A／B／C 加權目標價 "&TEXT(Val!C{VR["wb"]},"#,##0")&"／"&TEXT(Val!D{VR["wb"]},"#,##0")&"／"&TEXT(Val!E{VR["wb"]},"#,##0")&" 圓；FY2032 AI 淨效果 A／B／C 為 "&TEXT(Seg!K{SR["A"]["net"]}/1000,"#,##0")&"／"&TEXT(Seg!K{SR["B"]["net"]}/1000,"#,##0")&"／"&TEXT(Seg!K{SR["C"]["net"]}/1000,"#,##0")&" 十億圓。"')
if SE_BBE and sens:
    _row = lambda key: next((SE_ROWS[i] for i, c_ in enumerate(sens["cases"]) if c_["key"] == key), None)
    _o, _f, _t = _row("beta_src:own"), _row("cm_adj:fallback"), _row("wacc_adj:imp")
    _txt = lambda rw: f'TEXT(Sens!D{rw},"#,##0")&" 圓（"&TEXT(Sens!D{rw}/{I("px")}-1,"+0.0%;-0.0%")&"，"&Sens!I{rw}&"）'
    if _o and _f and _t:
        Rm["A11"] = (f'="六、評等的邊界：採用 β 高於 "&TEXT(Sens!D{SE_BBE},"0.00")&"（WACC "&TEXT(Sens!E{SE_BBE},"0.0%")&"）降為中立、低於 "&TEXT(Sens!D{SE_BBE + 1},"0.00")&" 升為強力買進；'
                     f'改回本公司實測 β 為 "&{_txt(_o)}；相對倍數改用規格退路值 1.00 為 "&{_txt(_f)}；國際業務改用公司減損測試的折現率為 "&{_txt(_t)}。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="電通集團："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 圓（上檔 "&TEXT({VB("up")},"+0.0%;-0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "公司以淨營收（營收扣營業成本）與調整後營業利益管理；本模型直接用四個報告分部（日本、Americas、EMEA、APAC）的淨營收與調整後營業利益率，加其他與消除、總部費用等於集團數，核對差 0。"
Rm["A16"] = "命題模組為原型 L＋A：國際三分部按工時計價（自動化、價格保留、新服務、客戶自製流失），日本套部分自動化（k_jp）與日本 AI 淨效果 u；國際另加重組改善 mi_d、總部費用削減 cen_cut。各分部 AI 前成長率、自動化比例、價格保留率、新服務、流失與 u 皆為 Assumed，情境分化依據見 In 頁。"
Rm["A17"] = "國際事業：2025 年起評估出售，2026 年改為自行整頓（減法人、成本減 500 億圓以上、FY2027 無虧損市場、FY2028 利益率 16%）；本模型只計一半的總部削減與 EMEA、APAC 1.5 點利益率改善，Americas 不計改善（公司減損測試假設 16.6%～18.2%，低於現況），不假設出售或達成 16%。FY2025 商譽減損 396.1bn、FY2025 與 FY2026 停發股利；2026 第一季出售電通銀座大樓（利益 29.6bn）屬一次性，不進 NOPAT。Comparable 主腿為 P/S；rel_mult：" + RM_TXT + "。"
Rm["A18"] = "未做事項：股票薪酬加回 DCF 只作對照（不進加權目標價）；事前驗證；匯率：國際三分部占淨營收約 58%，本模型以 2026 年日圓口徑外推、不另做匯率走勢；2026-12-18 美元兌日圓 161.5 為近年弱勢日圓，若日圓回升，以日圓計的國際營收與利潤會下降，屬未建模的下檔；Tokenomics 自用 AI 讀法 2 與 Wattonomics 對照不適用：電通不自建算力。"
Rm["A19"] = (f'="合理性關卡（工作單 G3 第 3 條）："&IF({VB("g3_flag")}=1,"觸發，須診斷：","未觸發；")&"DCF 目標價÷現價 "&TEXT({VB("g3_dcf")},"0.00")&"、EV 最小值 "&TEXT({VB("g3_ev")}/1000,"#,##0")&" 十億圓、FY2026 淨營收對指引差 "&TEXT({VB("g3_rev")},"0.0%")&"、調整後營業利益率相對差 "&TEXT({VB("g3_om")},"0.0%")&"、評等 "&{VB("valr")}&"；"&IF({VB("up")}>0.25,"cm_adj 須降到 "&TEXT({VB("cm_be")},"0.00")&" 以下評等才落到中立（診斷：現價隱含的 FY2032 利益率低於 2026 年扣除一次性利得後的水準，模型則假設日本小幅成長、重組費用退場、總部費用降目標的一半；WACC "&TEXT({VB("wacc")},"0.0%")&"、永續價值占 EV "&TEXT(Val!D{VR["tvsh"]},"0%")&"）","cm_adj 達 "&TEXT({VB("cm_be")},"0.00")&" 時評等升為買進")&"；恆等式核對皆為 0。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率 "&TEXT({I("rf_date")},"yyyy-mm-dd")&"（與現價日相差 "&TEXT({VB("stale_rf")},"0")&" 個交易日，"&{VB("stale_rf","C")}&"）；同業 P/S 價格日 {PP["as_of"]}（逾期 {PPC["n_stale"]} 家）；無風險利率取 Trading Economics 日本 10 年期（本模型自填；共用參數檔 JP 值為 {RFC["date"]}）。2026 第三季（2026-11-16 公布）已滾入。"')
Rm["A22"] = "主要失效條件（可觀察）：日本有機成長連續兩季為負、Americas FY2027 有機仍低於 −3%、國際三分部利益率未回升、大客戶續流失、商譽再減損（FY2025 末 Americas 商譽測試假設淨營收成長 −8.2%～1.5%、利益率 16.6%～18.2%）、日圓大幅升值。"
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("AI 取代創意、製作與媒體企劃工時（定價侵蝕）", "是", "a32、r 三情境；k_jp", "國際分部利益率、員工數"), ("客戶自製或改用平台 AI 工具、大客戶流失", "是", "d32 三情境；g_am27", "Americas、EMEA 有機成長"),
         ("日本國內成長放緩（電視廣告式微、平台分流）", "是", "g_jp、u32", "日本有機成長、日本利益率"), ("國際重組成效不如計畫", "是", "mi_d、mi_am、cen_cut、rx27、rx_run", "國際利益率、總部費用"),
         ("推論成本", "是", "Tokenomics 任務 5 成本，Sens 上界", "總部與其他費用")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "m9_jp/am/em/ap、y9_*、f25_*、m25_*、o9_*、g4_*、om_q4d、g_jp、g_am27、g_am、g_em、g_ap、mi_d、mi_am、cen_cut、salr、k_jp、hc26、hrs、hg、a27、a32_A/B/C、r_A/B/C、n27、n32_A/B/C、d27、d32_A/B/C、u27、u32_A/B/C、c_u、cs、tlen、cps、fxj、px_dec", "四分部淨營收、分部利益率、定價侵蝕、自製流失、新服務、日本淨增量、推論成本、AI 後人力、總部費用", "AI 前成長 → 自動化與流失 → 侵蝕；重組 → 國際利益率"),
      ("PL", "am_h1、am_run、h1_gain、m9_opu、m9_op、rx_q4、rx27、rx_run、oth9、q4_fin、oth_net、m9_ebt、m9_tax、m9_nci、tax、nci_pct、dep_r、capex_pct、lease_pct、li_pct、wc_k、m9_wc、wc_q4r、m9_acq、acq_q4、acq_run、dps_f", "調整後營業利益、IFRS 營業利益、EBITA、FCFF、淨利、EPS", "分部利益 − 總部 − 推論成本 → 調整後營業利益 → NOPAT → FCFF"),
      ("Val", "rf、beta_src、b_*、de_*、beta_adj、wacc_adj、erp、kd_sp、g_tv、ronic_sp、li_pct、w_dcf、cm_adj、股數與淨現金", "WACC、DCF、P/S Comparable、加權目標價、評等", "FCFF 折現＋同業 P/S × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.2（2026-12-24）：折現率改用同業 β（去槓桿後依本公司負債比加回）；同業比較不再重複扣非控制權益、每股改除流通股數、相對倍數改用本公司 5 年實測中位；Americas 利益率不再假設回升；營運資金回流率改用 2025 年實績；股權價值加入股票投資並扣退休福利負債與股票買取義務。v0.1.1（2026-12-24，Gemini 稽核第 26 批）：前三季數字改取決算短信原檔（權益法投資 62,797、營運資金流出 19,575、2025 前三季分部營業利益等）；租賃付款補上利息（原只計本金），終值也扣稅後租賃利息；股票薪酬改用實際金額；推論價格上界改讀 Tokenomics v22.6；15 列情境輸入補區間；營收與營業利益預測幾乎不變。v0.1（2026-12-21）：首版；結構以 Publicis（淨營收口徑、四條業務線）為樣板，改為四個報告分部（日本、Americas、EMEA、APAC；原型 L＋A）；季報處理參照 Omnicom；資料為 CSV（data/inputs/in.csv）＋建置程式。"
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$K$5")
wb.defined_names["px"] = DefinedName("px", attr_text=f"In!$E${IR['px']}")
wb.defined_names["px_date"] = DefinedName("px_date", attr_text=f"In!$E${IR['px_date']}")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "Q9R": Q9R, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "GATE": GATE, "TVC": TVC, "TV_END": TV_END, "YTD_OLD": YTD_OLD, "SE_BBE": SE_BBE, "RC_REV": RC_REV, "RC_END": RC_END, "RC_SBC": RC_SBC, "RC_END2": RC_END2, "CPS": CPS,
          "OWN_REL": OWN_REL, "RM_OK": RM_OK, "RM_PRE_MED": RM_PSR, "OMR": OMR, "CHKQ": CHKQ, "SEGQ": SEGQ}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
