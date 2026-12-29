#!/usr/bin/env python3
"""Publicis Groupe 個股模型 v0.3（原型 L＋D：按人力計價的服務淨營收＋資料與平台淨營收；三大業務〔Connected Media、Intelligent Creativity、Technology〕＋LiveRamp → 損益表 → FCFF DCF＋P/S Comparable）。
用法：python3 build_publicis.py <raw.xlsx> [--sens data/sens_v01_20261221.json] [--rowmap rowmap.json] [--rev data/rev_solve_v01.json] [--set key=value ...]
所有計算為活公式；輸入在 In 頁（藍字），寫死的輸入值由 data/inputs/in.csv 擁有。LibreOffice 重算後才有快取值。本版未做事前驗證。
樣板：software_ai/omnicom（同次產業，原型 L＋A）；歐股、半年報與歐元處理參照 software_ai/teleperformance。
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
VER, VDATE = "0.3", os.environ.get("VDATE", "20261229")
SLUG = "publicis"
DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(DATA, "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC, RFC, FXC = PX.close("PUB"), PX.rf("FR"), PX.fx("EURUSD")
PXD = datetime.date.fromisoformat(PXC["date"]); RFD = datetime.date.fromisoformat(RFC["date"])
PXF = "closes_%s.csv" % PX.DATE; PPF = "peer_ps_%s_%s.json" % (PX.DATE, SLUG)
PP = json.load(open(os.path.join(DATA, "relmult_hist", "out", PPF), encoding="utf-8"))
PPC = PP["companies"][SLUG]["groups"]["all"]
RM = json.load(open(os.path.join(DATA, "relmult_hist", "out", SLUG + ".json"), encoding="utf-8"))
RM_VP = RM.get("valid_points") or {}
# 半年報公司（規格第 1 節 2026-12-07 預設 B）：有效點涵蓋滿 5 年即有效；Publicis 本身是半年報公司，例外適用（不同於 Omnicom 的同業半年報）
RM_OK = RM.get("geo_base") is not None and (bool(RM_VP.get("meets_12")) or (bool(RM_VP.get("semiannual")) and bool(RM_VP.get("ps_valid"))))
RM_BASE = RM["geo_base"] if RM_OK else 1.0
RM_LO = (RM.get("sens") or {}).get("low") if RM_OK else 1.0
RM_HI = (RM.get("sens") or {}).get("high") if RM_OK else 1.0
RM_METHOD = (RM.get("method_version") or "v2").split("（")[0]
RM_PTS = [(p["q"], p["rel"]) for p in RM["groups"]["all"]["ps_series"] if p.get("rel") is not None]
_pre = sorted(v for q, v in RM_PTS if q < "2023-12-31")
RM_PRE_MED = (_pre[len(_pre) // 2] + _pre[(len(_pre) - 1) // 2]) / 2 if _pre else None   # 2021-12～2023-06（資料與科技重估前）中位
OWN_PS = PP["companies"][SLUG]["own_ps"]
OWN_REL = OWN_PS / PPC["peer_median_ps"]
RM_TXT = ("PS 序列 %s～%s，%d 個半年點（本公司為半年報公司，涵蓋 %.2f 年，依規格第 1 節半年報規則有效）、PSG 0 點；PS 讀數 %.2f（Sens 低高 %.2f／%.2f＝序列最低／最高）；"
          "2021-12～2023-06 四點中位 %.2f，2023-12 起升到 1.95–2.61（資料與科技業務重估）；現行 P/S 相對值 %.2f" % (
              RM["window"]["first"], RM["window"]["last"], RM_VP.get("ps", 0), RM_VP.get("ps_cover_years", 0), RM.get("ps_reading") or float("nan"),
              RM_LO, RM_HI, RM_PRE_MED or float("nan"), OWN_REL))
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
FY25 = "Publicis 2025 年度業績新聞稿（2026-02-03）https://www.publicisgroupe.com/sites/default/files/press-releases/2026-02/CP_FY%202025_ENG.pdf"
H1PR = "Publicis 2026 上半年業績新聞稿（2026-07）https://www.publicisgroupe.com/sites/default/files/press-releases/2026-07/Communiqu%C3%A9%20de%20presse%20-%202026.06%20-%20EN_0.pdf"
H1SL = "Publicis 2026 上半年法說簡報 https://documents.publicisgroupe.com/resultats2026/Slides-H1-2026-FINAL-Mise-en-ligne.pdf"
Q3PR = "Publicis 2026 第三季營收新聞稿（2026-10-13；menafn 轉載 https://menafn.com/1111798458/Publicis-Groupe-Third-Quarter-2026-Revenue）"
LRK = "LiveRamp 10-K FY2026（截至 2026-03-31；SEC 0000733269-26-000025）與 10-Q（0000733269-26-000047、0000733269-26-000053），data.sec.gov XBRL"
LRD = "exchange4media 2026-11-03（Publicis 完成收購 LiveRamp 公告轉載）https://www.exchange4media.com/announcements-news/publicis-groupe-completes-217-billion-liveramp-acquisition-launches-ai-growth-engine-159806.html"
SAF = "StockAnalysis 預測頁 https://stockanalysis.com/quote/epa/PUB/forecast/（S&P Global 共識；頁面更新 2026-10-14，Q3 營收公告後）"
RES = "software_ai/publicis/data/research_publicis.md、facts_publicis.csv"
INP = []

import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def add(key, label, unit, lo, base, hi, tag, src, inc=""):
    if tag == IP and not inc: raise SystemExit(f"{key}: Interested-party 須填來源誘因")
    INP.append(_tdb.own_row((key, label, unit, lo, base, hi, tag, src, inc), __file__, has_src2=False))


# ---------------- 市場與資本結構
add("px_date", "股價基準日（收盤）", "日期", None, PXD, None, D0, "software_ai/data/px/%s（Yahoo Finance 日線收盤，未還原股利；經 data/tools/px.py 讀取）" % PXF)
add("px", "現價（%s 收盤）" % PXS, "EUR/股", None, PXC["close"], None, D0, "software_ai/data/px/%s 代號 PUB（PUB.PA，Euronext Paris；Yahoo Finance 日線收盤；單一來源；與 markets/invest_map/data/closes_extra_20261221_b2.csv 的 PUB.PA 2026-12-18 收盤 101.70 相同）" % PXF)
add("bs_date", "資產負債表日（2026 上半年底）", "日期", None, datetime.date(2026, 6, 30), None, D0, H1PR + " 資產負債表")
add("sh_basic", "普通股流通股數（2026-06-30；已扣庫藏股）", "M股", None, 249.721, None, D0, H1PR + "：Outstanding shares at June 30, 2026 249,721,079；第二來源 StockAnalysis 統計頁 Shares Outstanding 249.72M（2026-11-08）")
add("sh_dil", "稀釋股（績效與免費配股計畫；上半年稀釋平均 − 基本平均）", "M股", None, 1.647, None, DE, H1PR + " EPS 附註：稀釋股數 251,676,436 − 基本平均（254,311,860 − 庫藏 4,282,666＝250,029,194）")
add("cash", "現金及約當現金（2026-06-30；季節性低點）", "EUR M", None, 2111.0, None, D0, H1PR + " 資產負債表（2025-12-31 為 4,031；營運資金下半年回流）")
add("debt", "金融負債總額（2026-06-30；公司毛債務口徑，含衍生性工具與 earn-out／買斷承諾；不含租賃負債）", "EUR M", None, 3326.0, None, D0, H1SL + " Gross debt 3,326（資產負債表長期借款 3,117＋短期 184＝3,301，差額為衍生性工具）；淨債務 1,215＝3,326 − 2,111，與新聞稿一致；同頁毛債務表列 Earn out / Buy out 550，已含在 3,326 內，不另扣；租賃負債 2,142 不列債務，因 FCFF 已扣租賃付款（見 lease_pct）")
add("nci", "非控制權益（2026-06-30；帳面為負值）", "EUR M", None, -23.0, None, D0, H1PR + " 資產負債表：Non-controlling interests (23)；自企業價值扣除（負值等於加回）")
add("div_h2", "FY2025 股利總額（2026 年 7 月發放；資產負債表日後付現，自淨現金扣除）", "EUR M", None, 936.0, None, D0, H1PR + " 權益變動表：股利 (936)（每股 3.75）；上半年現金流量表對母公司股東股利為 0，7 月才付現；DCF 的 FY2026 下半年 FCFF 不含股利，故自 6-30 淨現金扣除")
add("pens", "退休金與其他長期福利負債（2026-06-30；非流動 274＋流動 17）", "EUR M", None, 291.0, None, D0, H1PR + " 資產負債表 Pension commitments and other long-term benefits（第 14 頁）；以稅後金額自股權價值扣除")
add("assoc_bs", "權益法投資帳面值（2026-06-30）", "EUR M", None, 45.0, None, D0, H1PR + " 資產負債表 Equity-accounted investees 45（2025-12-31 為 68）；權益法損益不在 FCFF 內，故以帳面值加入估值橋")
add("oncfa", "其他非流動金融資產（2026-06-30；不計入估值橋，只作對照）", "EUR M", None, 304.0, None, D0, H1PR + " 資產負債表 Other non-current financial assets 304（2025-12-31 為 287）；年報附註 16：創投投資、租賃押金、關聯企業貸款、轉租應收、退休金盈餘，多與營運相連、無法確定可變現，不計入淨現金；計入的影響列在 Val 頁對照列")
add("dps", "每股股利（FY2025，2026 年 7 月發放）", "EUR/股", None, 3.75, None, D0, FY25 + "：擬配 3.75（FY2024 3.60）；上半年權益變動表股利 (936)")
add("rf_date", "無風險利率基準日", "日期", None, RFD, None, D0, "software_ai/data/market_params_%s.json（px.rf(\"FR\")）" % PX.DATE)
add("rf", "無風險利率（法國 10 年期公債）", "比例", 0.04, RFC["value"], 0.05, RFC["tag"], "software_ai/data/market_params_%s.json：%s" % (PX.DATE, RFC["source"]), "非官方收盤、單一來源" if RFC["tag"] == IP else "")
add("beta_raw", "Beta（Blume 調整後用；單一來源）", "—", 0.5, 0.64, 1.0, D0, "StockAnalysis 統計頁 Beta (5Y) 0.64（https://stockanalysis.com/quote/epa/PUB/statistics/，頁面更新 2026-11-08）；第二來源未取得（試過 gurufocus 搜尋結果為墨西哥掛牌代號，不適用）；區間 0.5–1.0")
add("erp", "股權風險溢酬", "比例", 0.04, 0.05, 0.06, AS, "DCF 標準規格預設 5%（4–6%）")
add("kd_sp", "稅前債務信用利差（相對 rf）", "比例", 0.005, 0.009, 0.015, AS, "FY2025 利息費用 115 ÷ 平均借款約 3,500＝約 3.3%（新聞稿，Derived）；2026-09 新發 5 億歐元債；以利差假設（BBB+ 級）")
add("g_tv", "永續成長率", "比例", 0.02, 0.03, 0.04, AS, "DCF 標準規格預設 3%（2–4%）")
add("ronic_sp", "RONIC 減 WACC 的利差", "比例", -0.02, 0.0, 0.02, AS, "DCF 標準規格預設 RONIC＝WACC（新投資價值中性）")
add("tax", "稅率（NOPAT 與損益）", "比例", 0.24, 0.259, 0.27, AS, "公司預估 2026 有效稅率 25.9%（上半年新聞稿，Interested-party）；FY2025 25.1%、FY2024 24.9%（Verified）")
add("w_dcf", "DCF 權重（其餘為 Comparable）", "比例", 0.3, 0.5, 0.7, AS, "原則第 4 節預設 50／50")
add("cm_adj", "Comparable 倍數調整係數（本公司對同業中位數的歷史相對倍數；rel_mult 基準）", "倍", RM_LO, RM_BASE, RM_HI, DE if RM_OK else AS,
    "software_ai/data/relmult_hist/out/publicis.json（產生日 %s；方法 %s）：%s；低／高＝sens.low／sens.high（序列最低／最高）；同業 OMC、WPP_L、DENTSU、HAVAS（companies.d/publicis.json）" % (RM.get("generated", "—"), RM_METHOD, RM_TXT))
add("ps_use_db", "同業 P/S 來源切換（0＝現價日同業 P/S；1＝資料庫最近一季中位；Sens 對照案）", "旗標", None, 0, None, AS, "G7 第 2 條：Sens 對照案，基準 0")
add("ps_med_db", "同業 P/S：資料庫最近一季中位（對照用）", "倍", None, PPC["db_last_quarter"]["median"], None, DE, PPF + " db_last_quarter（季末 %s，%d 家；Derived）" % (PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["n_peers"]))
add("sbc_pct", "股票薪酬占營收（只用於「股票薪酬加回」DCF 對照讀數）", "比例", None, 0.0050, None, DE, H1PR + " 現金流量表 Share-based payments 44 ÷ 營收 8,734＝0.50%；低於 15%，G13 延伸期收斂不適用")
# ---------------- FY2026 基期（上半年實績＋第三季淨營收實績＋第四季估計）
add("h1_nr", "2026 上半年淨營收（net revenue）", "EUR M", None, 7229.0, None, D0, H1PR + "（2025 上半年 7,152）")
add("h1_rev", "2026 上半年營收（含代墊 pass-through 1,505）", "EUR M", None, 8734.0, None, D0, H1PR)
add("q3_nr", "2026 第三季淨營收", "EUR M", None, 3808.0, None, D0, Q3PR + "（2025 第三季 3,529；有機 +5.0%、匯率 +52、併購 +50）")
add("q3_rev", "2026 第三季營收（含代墊）", "EUR M", None, 4614.0, None, D0, Q3PR + "（2025 第三季 4,134）")
add("q4_25_nr", "2025 第四季淨營收（FY2025 14,547 − 前三季 10,681）", "EUR M", None, 3866.0, None, DE, FY25 + "；前三季見 " + Q3PR)
add("g4q", "2026 第四季淨營收相對 2025 第四季的報告成長（有機＋小型併購＋匯率；LiveRamp 另列）", "比例", 0.04, 0.06, 0.08, AS, "公司稱第四季有機成長落在全年 +4.5%～+5% 區間內（Q3 新聞稿，Interested-party）；第三季小型併購貢獻 +50（約 1.4%）、匯率 +52；基準 6%")
add("org_lo", "FY2026 淨營收有機成長指引下緣", "比例", None, 0.045, None, IP, Q3PR + "：+4.5% to +5%（7 月由 +4%～+5% 上修）", "公司指引")
add("org_hi", "FY2026 淨營收有機成長指引上緣", "比例", None, 0.05, None, IP, Q3PR, "公司指引")
add("fxacq9", "前九月匯率＋併購對淨營收的影響（占 2025 前九月淨營收）", "比例", None, -0.0130, None, DE, Q3PR + "：匯率 (276)、併購淨額 +137，÷ 2025 前九月淨營收 10,681")
add("om_g", "FY2026 營業利潤率指引（略高於 18.2%）", "比例", None, 0.182, None, IP, Q3PR + "：operating margin slightly above 18.2%", "公司指引")
add("fcf_g", "FY2026 營運資金變動前自由現金流指引", "EUR M", None, 2200, None, IP, Q3PR + "：circa EUR 2.2bn（EUR＝1.161 USD）", "公司指引")
add("sh_cm", "Connected Media 占淨營收（2026 第三季）", "比例", None, 0.62, None, IP, Q3PR + "：Connected Media 62%（高個位數成長）", "公司自編業務分類，四捨五入到百分點")
add("sh_ic", "Intelligent Creativity 占淨營收（2026 第三季）", "比例", None, 0.25, None, IP, Q3PR + "：Intelligent Creativity 25%（低個位數成長）", "公司自編業務分類")
add("sh_te", "Technology（Publicis Sapient）占淨營收（2026 第三季）", "比例", None, 0.13, None, IP, Q3PR + "：Technology 13%（低個位數衰退；上半年中個位數衰退，H1 簡報）", "公司自編業務分類")
add("pt_r", "代墊（pass-through）占淨營收", "比例", None, 0.2093, None, DE, Q3PR + "：前九月營收 13,348 − 淨營收 11,038＝2,310，÷ 11,038（FY2025 2,852÷14,547＝19.6%）")
# H1 2025 與 H2 2025（FY2026 下半年成本估計用）
add("h1_sal", "2026 上半年人事與自由工作者成本（含重組 76）", "EUR M", None, 4821.0, None, D0, H1PR + "（2025 上半年 4,835）")
add("h1_sal25", "2025 上半年人事與自由工作者成本（含重組 63）", "EUR M", None, 4835.0, None, D0, H1PR)
add("h1_nr25", "2025 上半年淨營收", "EUR M", None, 7152.0, None, D0, H1PR)
add("h1_om25", "2025 上半年營業利潤（operating margin）", "EUR M", None, 1242.0, None, D0, H1PR)
add("h1_dep25", "2025 上半年折舊攤銷（不含收購無形資產）", "EUR M", None, 259.0, None, D0, H1PR)
add("h1_oox", "2026 上半年其他營業費用（不含代墊；含 LiveRamp 交易費用 7）", "EUR M", None, 881.0, None, D0, H1PR + "：Other operating costs 2,386 − pass-through 1,505")
add("h1_dep", "2026 上半年折舊攤銷（不含收購無形資產；含使用權資產）", "EUR M", None, 266.0, None, D0, H1PR)
add("om_h2d", "FY2026 下半年營業利潤率相對 2025 下半年的變動", "比例", -0.005, 0.002, 0.008, AS, "2025 下半年營業利潤率 19.0%（FY2025 2,648 − 上半年 1,242，÷ 7,395，Derived）；全年指引略高於 18.2%（Interested-party）；上半年與去年同為 17.4%；基準 +0.2 點")
# ---------------- 命題（原型 L＋D）
add("hc26", "員工數（約）", "千人", None, 114, None, IP, FY25 + "、" + Q3PR + "：around 114,000 professionals", "公司自揭約數")
add("hrs", "每人年可計費工時", "小時/年", 1400, 1600, 1800, AS, "公司不揭露；廣告代理業無利用率揭露，取低於 IT 服務（1,880×利用率）的值；只影響每工時淨營收與代理任務數（推論成本），不影響營收")
add("hg", "AI 前員工數成長（任務數與所需人力換算用）", "比例/年", 0.0, 0.01, 0.02, AS, "員工數 FY2025、2026 前三季都約 114,000（公司自揭約數）；基準 1%")
add("g_cm", "AI 前 Connected Media 淨營收成長（媒體、資料、商務；不含 LiveRamp）", "比例/年", 0.03, 0.06, 0.09, AS, "2026 第三季 Connected Media 高個位數成長、上半年 AI-powered marketing services 有機 +6.5%（Q2，H1 簡報，Interested-party）；基準 6% 不外推")
add("g_ic", "AI 前 Intelligent Creativity 淨營收成長（創意與製作）", "比例/年", 0.0, 0.02, 0.04, AS, "2026 第三季低個位數成長（Interested-party）；同業 WPP Creative 第三季 −5.1%（6-K 2026-10-29，Verified）")
add("g_te", "AI 前 Technology（Publicis Sapient）淨營收成長", "比例/年", -0.02, 0.02, 0.05, AS, "2026 上半年中個位數衰退、第三季低個位數衰退、美國轉正（Interested-party）；客戶延後轉型專案；基準假設 2027 起恢復 2%")
add("k_cm", "Connected Media 的自動化強度（相對創意與科技顧問的工時自動化比例）", "比例", 0.3, 0.5, 0.8, AS, "媒體企劃與購買已高度程式化，剩下的人力在策略、資料與客服；無揭露；基準 0.5")
add("a27", "AI 自動化工時占比 FY2027（創意與科技顧問；相對 FY2026 基期的增量；情境共同）", "比例", 0.0, 0.02, 0.05, AS, "公司自稱 Marcel 與自動化使利潤率提升（H1 簡報，無期間，Interested-party）；起點取 unit_economics L_a 區間下緣，與 Omnicom 同")
add("n27", "AI 新服務營收占 AI 前創意與科技淨營收 FY2027（情境共同）", "比例", 0.0, 0.01, 0.03, AS, "公司稱 AI 相關淨營收 2023 年起年增約 20%，金額標示不清（H1 簡報）；起點為假設")
add("d27", "客戶自製或改用平台 AI 工具流失的創意與科技淨營收占比 FY2027（情境共同）", "比例", 0.0, 0.01, 0.03, AS, "公司稱過去 12 個月無重大客戶流失、留存率近 100%（H1 簡報，Interested-party）；同業 WPP 前三季淨營收 LFL −3.9%（Verified）為產業侵蝕訊號")
add("u27", "AI 對 Connected Media 淨營收的淨效果 FY2027（資料與身分帶來的增量 − 平台自助投放的分流；情境共同）", "比例", -0.02, 0.01, 0.03, AS, "Connected Media 高個位數成長、客戶需求含 AI 產品與服務（Q3 新聞稿，Interested-party）；平台 AI 投放工具的分流未揭露；起點為假設")
add("c_u", "Connected Media AI 增量的人事成本強度（相對整體人事成本率）", "比例", 0.3, 0.5, 1.0, AS, "資料與身分產品（Epsilon、LiveRamp 協作平台）以平台收費，人力需求低於按工時計價的服務；無揭露；基準 0.5")
add("tlen", "代理任務長度（人類完成時間）", "小時", None, TLEN, None, D0, "Tokenomics v22.6 IF_TaskLen 第 5 項（8 小時；長程代理任務）；快照 data/tokenomics_snapshot_v22.6.json")
add("cps", "每成功任務推論成本（美元；Sol 層級市場價；Terra 為低、Astra 為高）", "US$/件", CPS["Terra"], CPS["Sol"], CPS["Astra"], AN,
    "Tokenomics v22.6：任務 5 每次嘗試 token × 層級有效牌價 ÷ 成功率（IF_TaskTok*、IF_Price*、IF_TaskSucc）；公司未揭露 token 量與代理任務量；廣告創意、媒體規劃與科技顧問任務以長程代理任務類比。高端＝只動成本一邊的上界")
add("px_dec", "每件推論成本逐年變動（FY2028 起）", "比例/年", -0.25, 0.0, 0.0, AS, "價格路徑待 AI供應鏈 登錄；基準持平（保守）；低端每年降 25%")
add("cs", "自動化工時實際省下的人力成本比例（Publicis 成本端；相對被自動化工時的人力成本全額；讓價給客戶另由價格保留率 r 處理）", "比例", 0.3, 0.6, 1.0, AS, "無揭露；人事成本占淨營收 2026 上半年 65.6%、2025 上半年 66.7%（不含重組；H1 簡報，Interested-party）；0.6＝省下的人力一部分被再培訓、工具與資料成本吃掉；與 Omnicom 同")
add("fxu", "美元換歐元匯率（EURUSD；LiveRamp 收購價、營收與推論成本換算）", "USD/EUR", 1.07, 1.15, 1.17, AS, "收購完成日（約 2026-11 初）匯率未取得；Q3 新聞稿指引口徑 1.161、上半年 1.155（Interested-party）；%s 收盤 %.4f（software_ai/data/px/%s）；基準 1.15" % (FXC["date"], FXC["rate"], PXF))
# ---------------- LiveRamp（2026-11 初完成；FY2026 併入約 2 個月）
add("lr_rev", "LiveRamp 近 12 個月營收（至 2026-09-30）", "US$M", None, 847.0, None, DE, LRK + "：FY2026（2025-04～2026-03）812.9 − 2025-04～09 394.7 ＋ 2026-04～09 428.7")
add("lr_g", "LiveRamp 營收成長", "比例/年", 0.03, 0.07, 0.10, AS, "2026 年 7–9 月營收 214.7 對去年同期 199.8＝+7.4%（10-Q，Verified）；基準 7%")
add("lr_om", "LiveRamp 營業利益率（併入後，含股票薪酬，不含收購攤銷）", "比例", 0.08, 0.15, 0.25, AS, "LiveRamp FY2026 GAAP 營業利益 83.5 ÷ 營收 812.9＝10.3%、股票薪酬 83.0（加回後約 20.5%）（10-K，Verified）；併入後無綜效目標；基準 15%")
add("lr_m26", "LiveRamp FY2026 併入月數", "月", None, 2, None, DE, LRD + "：2026-11-03 報導已完成收購（確切交割日未載明）；以 11–12 月兩個月計")
add("lr_ev", "LiveRamp 收購企業價值（每股 38.50 美元全現金；股權價值 2,546 含取得淨現金 379）", "US$M", None, 2167.0, None, IP, LRD + "；2026-05-17 宣布（Euronext 公告）；交易雙方公告經媒體轉載，Publicis 交割公告原文未取得", "收購方與被收購方公告（交易當事人）")
add("lr_am", "LiveRamp 收購無形資產攤銷（每年）", "EUR M", 50, 100, 160, AS, "收購價格分攤未公布；企業價值約 19 億歐元，假設約一半為客戶與技術無形資產、8–10 年攤銷")
# ---------------- 成本結構
add("am_h1", "2026 上半年收購無形資產攤銷", "EUR M", None, 109.0, None, D0, H1PR + "（FY2025 212、FY2024 234）")
add("am_run", "FY2027 起每年收購無形資產攤銷（不含 LiveRamp）", "EUR M", 180, 220, 260, AS, "FY2025 212、2026 上半年 109（新聞稿，Verified）；基準 220")
add("h1_imp", "2026 上半年減損減非經常收入（6 − 3）", "EUR M", None, 3.0, None, D0, H1PR + "：Impairment loss 6、Non-current income 3")
add("oo_dr", "其他營業費用率逐年變動（FY2027 起）", "百分點/年", -0.002, 0.0, 0.002, AS, "規則：比率無證據時持平")
add("h1_fin", "2026 上半年財務收支淨額（含租賃利息與 earn-out 重估）", "EUR M", None, -66.0, None, D0, H1PR + "：Financial result (66)（2025 上半年 (5)）")
add("h1_assoc", "2026 上半年權益法投資損益", "EUR M", None, -5.0, None, D0, H1PR)
add("h2_fin", "2026 下半年財務收支淨額（含 LiveRamp 收購的利息）", "EUR M", -140, -100, -70, AS, "2025 下半年 −154（FY2025 −159 − 上半年 −5，Derived）；2026 上半年 −66；9 月新發 5 億歐元債、11 月支付 LiveRamp 價款")
add("oth_net", "FY2027 起財務收支淨額（淨債務利息＋租賃利息＋其他）", "EUR M", -280, -210, -150, AS, "FY2025 −159（淨債務利息淨額 +8、其他財務 −108、earn-out −59；Verified）；LiveRamp 後淨債務增加約 19 億歐元 × 約 3.5%")
add("h1_tax", "2026 上半年所得稅", "EUR M", None, 281.0, None, D0, H1PR)
add("nci_pct", "非控制權益占淨利比例", "比例", 0.0, 0.005, 0.01, DE, "FY2025 8 ÷ 1,661＝0.5%；2026 上半年 4 ÷ 797（新聞稿）")
add("capex_pct", "資本支出占淨營收", "比例", 0.013, 0.017, 0.02, DE, "FY2025 250 ÷ 14,547＝1.72%；FY2024 238 ÷ 13,965＝1.70%；2026 上半年 92 ÷ 7,229＝1.27%")
add("lease_pct", "租賃付款（本金＋利息）占淨營收", "比例", 0.028, 0.031, 0.034, DE, "FY2025 367＋86＝453 ÷ 14,547＝3.11%；FY2024 453 ÷ 13,965＝3.24%；2026 上半年 219 ÷ 7,229＝3.03%；FCFF 扣租賃付款、租賃負債不列債務（與公司自由現金流定義一致）")
add("li_pct", "租賃付款中的利息比例（兩處使用：終值另扣稅後租賃利息；現金財務收支扣回租賃利息以免重複）", "比例", 0.17, 0.19, 0.21, DE, "FY2025 租賃利息 86 ÷ 租賃付款 453＝19.0%；2026 上半年 41 ÷ 219＝18.7%（新聞稿現金流量表）")
add("eo26", "FY2026 財務收支中的 earn-out 重估（非現金；上半年實績，下半年假設 0）", "EUR M", None, -5.0, None, D0, H1PR + "：earn-out 重估費用 5，已在上半年財務收支 (66) 內")
add("h1_taxpd", "2026 上半年付現所得稅（公司自由現金流口徑）", "EUR M", None, 266.0, None, D0, H1SL + " 自由現金流表 Tax paid (266)（2025 上半年 (350)）；同期帳面所得稅 281（h1_tax）")
add("wc_k", "營運資金增加占營收增量比例（負值＝流入）", "比例", -0.10, 0.0, 0.10, AS, "代理商應付媒體款大於應收；年度營運資金變動 FY2025 +234 流入、FY2024 −161（新聞稿，Verified），方向不穩，基準 0")
add("h1_wc", "2026 上半年營運資金季節性流出", "EUR M", None, 2089.0, None, D0, H1PR + "：Change in WCR (2,089)（2025 上半年 (1,745)，FY2025 全年 +234 流入）")
add("wc_h2r", "上半年營運資金流出在下半年回流的比例（FY2026 FCFF 的季節性承重假設）", "比例", 0.8, 1.0, 1.0, AS, "2025 上半年流出 1,745、全年流入 234，下半年回流 1,979（113%，Derived）；資產負債表日用季節性低點現金 2,111，口徑一致；低案回流八成")
add("acq_h2", "2026 下半年小型併購現金（不含 LiveRamp）", "EUR M", 0, 100, 300, AS, "上半年 663（Adge.AI、160over90 等；新聞稿）；FY2025 670、FY2024 915")
add("acq_run", "FY2027 起每年併購現金", "EUR M", 0, 0, 700, AS, "預測只計有機成長、不計併購帶來的營收，所以併購支出基準為 0（假設併購價值中性，NPV＝0）；FY2025 670、FY2024 915；高端 700 為只扣支出、不計營收的保守案")
add("h1_ocf", "2026 上半年營業現金流（含營運資金流出 2,089）", "EUR M", None, -794.0, None, D0, H1PR + " 現金流量表（公司自由現金流＝營業現金流 − 利息 − 租賃付款）")
add("h1_sbc", "2026 上半年股份基礎給付（現金流量表加回）", "EUR M", None, 44.0, None, D0, H1PR + " 現金流量表")
add("h1_capex", "2026 上半年資本支出", "EUR M", None, 92.0, None, D0, H1PR + " 現金流量表")
add("h1_lease", "2026 上半年租賃付款（本金 178＋利息 41）", "EUR M", None, 219.0, None, D0, H1PR + " 現金流量表")
add("h1_acq", "2026 上半年併購現金（扣取得現金）", "EUR M", None, 663.0, None, D0, H1PR + " 現金流量表")
add("sh26", "FY2026 稀釋股數（上半年稀釋平均）", "M股", None, 251.676, None, D0, H1PR + "：Diluted shares 251,676,436（僅 EPS 顯示）")
add("bb", "FY2027 起每年股數淨減少（僅 EPS 顯示）", "比例/年", 0.0, 0.007, 0.015, AS, "淨買回 FY2025 147、2026 上半年 181（新聞稿）；約占市值 0.7%")
add("cons_nr26", "賣方共識 FY2026 淨營收（僅 Recon 對照）", "EUR M", None, 15200, None, IP, SAF + "：revenue 2026 平均 15.2B（15.1B–15.3B；數值與淨營收相符）", "賣方預估")
add("cons_eps26", "賣方共識 FY2026 EPS（11 家；headline 口徑，與本模型 IFRS 稀釋 EPS 不可比；僅 Recon 對照）", "EUR/股", None, 7.87, None, IP, SAF + "：平均 7.87（7.44–8.03）", "賣方預估；調整後口徑")
add("cons_tp", "賣方平均目標價（16 家；僅 Recon 對照）", "EUR/股", None, 114.38, None, IP, SAF + "：平均 114.38、中位 115、低 90、高 135；共識評等 Buy", "賣方預估")
SC = {
 "a32": ("AI 自動化工時占比 FY2032（創意與科技顧問；占 AI 前工時；線性自 a27）", "比例", 0.10, 0.15, 0.25, AS, "三情境分化依據：創意、製作與程式開發的自動化強度。unit_economics L_a32 區間 0.15–0.60（Assumed）；與 Omnicom 同取區間下段", ""),
 "r": ("價格保留率（被自動化工時中仍向客戶收取的比例）", "比例", 0.50, 0.35, 0.20, AS, "分化依據：計價模式。代理費與科技顧問多按投入工時計價，工時減少時客戶要求降費；改按成果或平台計價的比例未揭露；unit_economics L_r 0.10–0.70", ""),
 "n32": ("AI 新服務營收占 AI 前創意與科技淨營收 FY2032（線性自 n27）", "比例", 0.10, 0.06, 0.03, AS, "分化依據：Marcel、CoreAI 與 AI 製作能否另外收費；公司未揭露 AI 營收金額", ""),
 "d32": ("客戶自製或改用平台 AI 工具流失的創意與科技淨營收占比 FY2032（線性自 d27）", "比例", 0.03, 0.06, 0.12, AS, "分化依據：客戶把創意、製作與數位轉型收回自製或直接用 Meta、Google 的 AI 廣告工具；同業 WPP 前三季淨營收 LFL −3.9%、Dentsu Q3 有機 −3.7%（Verified）；Publicis 前九月有機 +4.8%（Interested-party）", ""),
 "u32": ("AI 對 Connected Media 淨營收的淨效果 FY2032（相對 AI 前路徑；線性自 u27）", "比例", 0.08, 0.03, -0.04, AS, "分化依據：Epsilon 身分資料與 LiveRamp 協作平台讓客戶多買資料驅動的媒體與商務服務，或平台 AI 自助投放繞過代理商；無量化證據", ""),
 "tp_w": ("情境權重", "比例", 0.25, 0.5, 0.25, AS, "原則第 4 節預設 25／50／25", ""),
}
for k, v in SETS.items():
    for i, row in enumerate(INP):
        if row[0] == k: INP[i] = row[:4] + (v,) + row[5:]
    for p in SC:
        for j, s in enumerate("ABC"):
            if k == (f"{p}{s}" if p == "tp_w" else f"{p}_{s}"):
                t = list(SC[p]); t[2 + j] = v; SC[p] = tuple(t)

ws = SH["In"]
ws["A1"] = "Publicis Groupe 個股模型 輸入頁（藍字＝輸入；黑字＝公式）。金額 EUR M（另註者除外），會計年度＝日曆年，IFRS。半年報公司：最新完整財報為 2026 上半年，另有第三季淨營收。"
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
Q["A1"] = "Q 頁：公司公告的歷史數字（EUR M；IFRS）。Publicis 只出半年報與季營收：年度與上半年為完整損益，第三季只有營收與淨營收。每列單一標記。"
Q["A2"] = "營收（revenue）含代墊（pass-through：轉嫁給客戶的製作與媒體成本，零毛利）；淨營收（net revenue）＝營收 − 代墊，是公司管理與指引口徑。營業利潤（operating margin）＝淨營收 − 人事 − 其他營業費用 − 折舊攤銷（不含收購無形資產攤銷）。"
for j, h in enumerate(["指標", "FY2024", "FY2025", "單位", "來源", "標記", "來源誘因"], 1): Q.cell(3, j, h).font = BOLD
QR = {}
qdata = [
 ("rev", "營收（含代墊）", 16030, 17399, "EUR M", FY25 + " 損益表", D0, ""),
 ("pt", "代墊（pass-through）", 2065, 2852, "EUR M", FY25, D0, ""),
 ("nr", "淨營收（net revenue）", 13965, 14547, "EUR M", FY25, D0, ""),
 ("sal", "人事與自由工作者成本（含重組 136／151）", 9224, 9590, "EUR M", FY25, D0, ""),
 ("oox", "其他營業費用（不含代墊）", 1727, 1789, "EUR M", FY25, D0, ""),
 ("dep", "折舊攤銷（不含收購無形資產；含使用權資產）", 495, 520, "EUR M", FY25, D0, ""),
 ("om", "營業利潤（operating margin）", 2519, 2648, "EUR M", FY25, D0, ""),
 ("am", "收購無形資產攤銷", 234, 212, "EUR M", FY25, D0, ""),
 ("imp", "減損", 86, 37, "EUR M", FY25, D0, ""),
 ("nc", "非經常收入（費用）", 15, -5, "EUR M", FY25, D0, ""),
 ("ebit", "營業利益（operating income）", 2214, 2394, "EUR M", FY25, D0, ""),
 ("fin", "財務收支淨額（淨債務利息＋其他財務＋earn-out 重估）", 6, -159, "EUR M", FY25 + "：FY2025 +8 − 108 − 59；FY2024 +52 − 81 + 35", D0, ""),
 ("assoc", "權益法投資損益", -2, 3, "EUR M", FY25, D0, ""),
 ("ebt", "稅前利益（含權益法）", 2218, 2238, "EUR M", FY25, D0, ""),
 ("tax", "所得稅", 549, 577, "EUR M", FY25, D0, ""),
 ("ni_all", "淨利（含非控制權益）", 1669, 1661, "EUR M", FY25, D0, ""),
 ("ni", "歸屬母公司淨利", 1660, 1653, "EUR M", FY25, D0, ""),
 ("eps", "稀釋 EPS（IFRS）", 6.55, 6.52, "EUR/股", FY25, D0, ""),
 ("heps", "稀釋 headline EPS（公司調整口徑）", 7.30, 7.48, "EUR/股", FY25, IP, "非 IFRS，公司自訂調整"),
 ("sh", "稀釋股數", 253.566, 253.343, "M股", FY25, D0, ""),
 ("ocf", "營業現金流", 2301, 2943, "EUR M", FY25 + " 現金流量表", D0, ""),
 ("capex", "資本支出", 238, 250, "EUR M", FY25 + " 現金流量表", D0, ""),
 ("lease", "租賃付款（本金＋利息）", 453, 453, "EUR M", FY25 + " 現金流量表（FY2025 本金 367＋利息 86）", D0, ""),
 ("acq", "併購現金（扣取得現金）", 915, 670, "EUR M", FY25 + " 現金流量表", D0, ""),
 ("div", "支付母公司股東股利", 853, 903, "EUR M", FY25 + " 現金流量表", D0, ""),
 ("fcf", "營運資金變動前自由現金流（公司口徑）", 1838, 2032, "EUR M", FY25, IP, "公司自訂指標"),
 ("hc", "期末員工數（千人，約）", None, 114, "千人", FY25, IP, "公司自揭約數"),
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
CHKQ = []
for lab, f in (("核對：營收 − 代墊 − 淨營收（應為 0）", "{c}%d-{c}%d-{c}%d" % (QR["rev"], QR["pt"], QR["nr"])),
               ("核對：淨營收 − 人事 − 其他營業費用 − 折舊 − 營業利潤（應為 0）", "{c}%d-{c}%d-{c}%d-{c}%d-{c}%d" % (QR["nr"], QR["sal"], QR["oox"], QR["dep"], QR["om"])),
               ("核對：營業利潤 − 攤銷 − 減損 ＋ 非經常 − 營業利益（應為 0）", "{c}%d-{c}%d-{c}%d+{c}%d-{c}%d" % (QR["om"], QR["am"], QR["imp"], QR["nc"], QR["ebit"])),
               ("核對：營業利益 ＋ 財務 ＋ 權益法 − 稅前利益（應為 0；四捨五入差 ±2）", "{c}%d+{c}%d+{c}%d-{c}%d" % (QR["ebit"], QR["fin"], QR["assoc"], QR["ebt"])),
               ("核對：稅前利益 − 所得稅 − 淨利（應為 0）", "{c}%d-{c}%d-{c}%d" % (QR["ebt"], QR["tax"], QR["ni_all"]))):
    Q.cell(rr, 1, lab)
    for j, col in zip((2, 3), "BC"): Q.cell(rr, j, "=ROUND(" + f.format(c=col) + ",3)")
    CHKQ.append(rr); rr += 1
rr += 1
Q.cell(rr, 1, "上半年實績（EUR M）：2025 上半年對 2026 上半年").font = BOLD
rr += 1
for j, h in enumerate(["指標", "2025 上半年", "2026 上半年", "單位", "來源", "標記", "來源誘因", "年增"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
Q9R = {}
h1data = [
 ("h_rev", "營收（含代墊）", 8483, f"={I('h1_rev')}", "EUR M", H1PR, D0, ""),
 ("h_pt", "代墊（pass-through）", 1331, 1505, "EUR M", H1PR, D0, ""),
 ("h_nr", "淨營收", f"={I('h1_nr25')}", f"={I('h1_nr')}", "EUR M", H1PR, D0, ""),
 ("h_sal", "人事與自由工作者成本（含重組 63／76）", f"={I('h1_sal25')}", f"={I('h1_sal')}", "EUR M", H1PR, D0, ""),
 ("h_oox", "其他營業費用（不含代墊）", 816, f"={I('h1_oox')}", "EUR M", H1PR + "：其他營業成本 2,147／2,386 − 代墊", D0, ""),
 ("h_dep", "折舊攤銷（不含收購無形資產）", f"={I('h1_dep25')}", f"={I('h1_dep')}", "EUR M", H1PR, D0, ""),
 ("h_om", "營業利潤", f"={I('h1_om25')}", 1261, "EUR M", H1PR, D0, ""),
 ("h_am", "收購無形資產攤銷", 106, f"={I('am_h1')}", "EUR M", H1PR, D0, ""),
 ("h_ebit", "營業利益", 1102, 1149, "EUR M", H1PR, D0, ""),
 ("h_ebt", "稅前利益", 1098, 1078, "EUR M", H1PR, D0, ""),
 ("h_ni", "歸屬母公司淨利", 824, 793, "EUR M", H1PR, D0, ""),
 ("h_eps", "稀釋 EPS（IFRS）", 3.25, 3.15, "EUR/股", H1PR, D0, ""),
 ("h_heps", "稀釋 headline EPS", 3.51, 3.52, "EUR/股", H1PR, IP, "非 IFRS，公司自訂調整"),
 ("h_fcf", "營運資金變動前自由現金流", 828, 950, "EUR M", H1PR, IP, "公司自訂指標"),
]
for key, lab, a, b2, unit, src, tag, inc in h1data:
    Q9R[key] = rr
    Q.cell(rr, 1, lab); Q.cell(rr, 2, a).font = BLUE; Q.cell(rr, 3, b2).font = BLUE
    Q.cell(rr, 8, f"=C{rr}/B{rr}-1"); Q.cell(rr, 4, unit); Q.cell(rr, 5, src); Q.cell(rr, 6, tag); Q.cell(rr, 7, inc)
    rr += 1
Q.cell(rr, 1, "核對：2026 上半年營收 − 代墊 − 淨營收（應為 0）"); Q.cell(rr, 3, f"=ROUND(C{Q9R['h_rev']}-C{Q9R['h_pt']}-C{Q9R['h_nr']},3)"); CHKQ.append(rr); rr += 1
Q.cell(rr, 1, "核對：2026 上半年淨營收 − 人事 − 其他營業費用 − 折舊 − 營業利潤（應為 0）"); Q.cell(rr, 3, f"=ROUND(C{Q9R['h_nr']}-C{Q9R['h_sal']}-C{Q9R['h_oox']}-C{Q9R['h_dep']}-C{Q9R['h_om']},3)"); CHKQ.append(rr); rr += 1
rr += 1
Q.cell(rr, 1, "第三季與前九月淨營收（EUR M）").font = BOLD; rr += 1
for j, h in enumerate(["指標", "2025", "2026", "單位", "來源", "標記", "來源誘因", "年增"], 1): Q.cell(rr, j, h).font = BOLD
rr += 1
q3data = [
 ("q3_nr", "第三季淨營收", 3529, f"={I('q3_nr')}", "EUR M", Q3PR, D0, ""),
 ("q3_rev", "第三季營收", 4134, f"={I('q3_rev')}", "EUR M", Q3PR, D0, ""),
 ("m9_nr", "前九月淨營收", 10681, 11038, "EUR M", Q3PR, D0, ""),
 ("m9_rev", "前九月營收", 12618, 13348, "EUR M", Q3PR, D0, ""),
 ("m9_na", "前九月淨營收：北美", 6608, 6782, "EUR M", Q3PR + "（有機 +4.8%）", D0, ""),
 ("m9_eu", "前九月淨營收：歐洲", 2556, 2648, "EUR M", Q3PR + "（有機 +4.5%）", D0, ""),
 ("m9_ap", "前九月淨營收：亞太", 920, 961, "EUR M", Q3PR + "（有機 +4.6%）", D0, ""),
 ("m9_me", "前九月淨營收：中東與非洲", 307, 296, "EUR M", Q3PR + "（有機 −5.0%）", D0, ""),
 ("m9_la", "前九月淨營收：拉丁美洲", 290, 351, "EUR M", Q3PR + "（有機 +16.3%）", D0, ""),
]
for key, lab, a, b2, unit, src, tag, inc in q3data:
    Q9R[key] = rr
    Q.cell(rr, 1, lab); Q.cell(rr, 2, a).font = BLUE; Q.cell(rr, 3, b2).font = BLUE
    Q.cell(rr, 8, f"=C{rr}/B{rr}-1"); Q.cell(rr, 4, unit); Q.cell(rr, 5, src); Q.cell(rr, 6, tag); Q.cell(rr, 7, inc)
    rr += 1
Q.cell(rr, 1, "核對：2026 前九月五個地區合計 − 前九月淨營收（應為 0）"); Q.cell(rr, 3, "=ROUND(" + "+".join(f"C{Q9R[k]}" for k in ("m9_na", "m9_eu", "m9_ap", "m9_me", "m9_la")) + f"-C{Q9R['m9_nr']},3)"); CHKQ.append(rr); rr += 1
Q.cell(rr, 1, "對照：2026 上半年＋第三季淨營收 − 前九月淨營收（公司公告各自四捨五入到百萬，差 −1 為進位差）"); Q.cell(rr, 3, f"=ROUND(C{Q9R['h_nr']}+C{Q9R['q3_nr']}-C{Q9R['m9_nr']},3)"); rr += 1
Q.cell(rr, 1, "淨營收有機成長（公司口徑）：2025 年 +5.6%；2026 Q1／Q2／Q3 +4.5%／+4.8%／+5.0%，前九月 +4.8%（Interested-party）。業務分類（Q3 2026 占淨營收）：Connected Media 62%（高個位數成長）、Intelligent Creativity 25%（低個位數）、Technology 13%（低個位數衰退）。美國占 59%。"); rr += 1
Q.cell(rr, 1, "同業對照（各公司公告）：WPP 前三季 revenue less pass-through costs LFL −3.9%；Omnicom 前三季核心有機 +5.8%（Interested-party 口徑）；Dentsu Q3 有機 −3.7%；Havas Q3 有機 +2.4%。")
Q_END = rr


def QH(key, y): return f"Q!${'BC'[HIST.index(y)]}${QR[key]}"
def Q9(key, col="C"): return f"Q!${col}${Q9R[key]}"


# ---------------- Seg 頁（命題模組；原型 L＋D）
S = SH["Seg"]
S["A1"] = ("命題模組（原型 L＋D）：淨營收＝Connected Media（媒體、資料與商務；AI 後加淨效果 u、扣部分自動化侵蝕）＋Intelligent Creativity 與 Technology（按工時計價；AI 後扣定價侵蝕與客戶自製流失、加 AI 新服務）＋LiveRamp（2026-11 併入）；營收＝淨營收＋代墊（零毛利）。"
           "AI 淨效果（淨營收口徑）＝新服務 − 定價侵蝕 − 自製流失 ＋ Connected Media 淨增量 − 推論成本（Tokenomics v22.6 快照）。")
S["A2"] = ("FY2026 為基期（上半年與第三季實績＋第四季估計；LiveRamp 另列）；三大業務按第三季占比分配。a、n、d、u 皆為相對基期的增量，三情境自 FY2027 起以 a32、r、n32、d32、u32 分化；FY2025 欄只列實績淨營收，FY2024 欄空白。"
           "Connected Media 的工時自動化為創意與科技的 k_cm 倍；u 增量的人事成本強度為 c_u（PL 頁）。")
SEGLAB = ["t", "core", "cm0", "ic0", "te0", "a", "acm", "n", "d", "u", "eros", "dis", "incr", "m_incr", "hc0", "rate", "hauto", "tasks", "cps", "inf", "net", "hc_ai",
          "seg_cm", "seg_ic", "seg_te", "rev", "seg_lr", "nr", "pt", "gross", "chk1"]
LABS = {"t": "年序（FY2026＝0）", "core": "核心淨營收（不含 LiveRamp；FY2025 實績；FY2026 上半年＋第三季實績＋第四季估計）",
        "cm0": "AI 前 Connected Media 淨營收", "ic0": "AI 前 Intelligent Creativity 淨營收", "te0": "AI 前 Technology 淨營收",
        "a": "自動化工時占比 a（創意與科技；相對 FY2026 基期）", "acm": "Connected Media 自動化工時占比（a × k_cm）", "n": "AI 新服務占 AI 前創意與科技淨營收 n", "d": "客戶自製與平台自助流失占比 d",
        "u": "AI 對 Connected Media 的淨效果 u（相對 AI 前路徑）",
        "eros": "AI 淨效果之一：定價侵蝕（自動化工時 ×（1−價格保留率）；三大業務合計）", "dis": "AI 淨效果之二：客戶自製與平台自助流失（創意與科技 × d）",
        "incr": "AI 淨效果之三：AI 新服務營收增量（創意與科技 × n）", "m_incr": "AI 淨效果之四：Connected Media 淨增量（cm0 × u）",
        "hc0": "AI 前人力（千人）", "rate": "每工時淨營收（FY2026 反推；EUR/小時）", "hauto": "被自動化工時（百萬小時）", "tasks": "代理任務數（百萬件）",
        "cps": "每成功任務推論成本（EUR；Tokenomics 美元價 ÷ 匯率）", "inf": "AI 淨效果之五：推論成本（Tokenomics 市場價）",
        "net": "AI 淨效果（新服務 − 侵蝕 − 流失 ＋ Connected Media 淨增量 − 推論成本；淨營收口徑）", "hc_ai": "AI 後所需人力（千人）",
        "seg_cm": "Connected Media", "seg_ic": "Intelligent Creativity", "seg_te": "Technology", "rev": "核心淨營收（三大業務合計；AI 後）",
        "seg_lr": "LiveRamp（2026-11 併入）", "nr": "淨營收（net revenue；核心＋LiveRamp）", "pt": "代墊（pass-through；核心淨營收 × 代墊率）", "gross": "營收（淨營收＋代墊）",
        "chk1": "檢查：三大業務＋LiveRamp − 淨營收"}
SR = {}
for si, s in enumerate("ABC"):
    r0 = 4 + si * (len(SEGLAB) + 4)
    S.cell(r0, 1, f"情境 {s}（{ {'A':'樂觀：自動化低、價格保留高、新服務多、流失少、資料增量大','B':'基準','C':'保守：自動化高、價格保留低、新服務少、流失多、平台分流媒體'}[s] }）").font = BOLD
    for y, c in YC.items():
        S[f"{c}{r0+1}"] = y + ("A" if y in HIST else "E"); S[f"{c}{r0+1}"].font = BOLD
    S.cell(r0 + 1, 1, "EUR M 除另註")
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
            S[R("core")] = f"={QH('nr', 'FY2025')}"
            continue
        if y == "FY2026":
            S[R("t")] = 0
            S[R("core")] = f"={I('h1_nr')}+{I('q3_nr')}+{I('q4_25_nr')}*(1+{I('g4q')})"
            S[R("cm0")] = f"={R('core')}*{I('sh_cm')}/({I('sh_cm')}+{I('sh_ic')}+{I('sh_te')})"
            S[R("ic0")] = f"={R('core')}*{I('sh_ic')}/({I('sh_cm')}+{I('sh_ic')}+{I('sh_te')})"
            S[R("te0")] = f"={R('core')}*{I('sh_te')}/({I('sh_cm')}+{I('sh_ic')}+{I('sh_te')})"
            for k in ("a", "acm", "n", "d", "u", "eros", "dis", "incr", "m_incr", "hauto", "tasks", "inf", "net"): S[R(k)] = 0
            S[R("hc0")] = f"={I('hc26')}"
            S[R("rate")] = f"={R('core')}*1000000/({R('hc0')}*1000*{I('hrs')})"
            S[R("cps")] = f"={I('cps')}/{I('fxu')}"
            S[R("hc_ai")] = f"={R('hc0')}"
            S[R("seg_lr")] = f"={I('lr_rev')}/{I('fxu')}*(1+{I('lr_g')})^0.25*{I('lr_m26')}/12"
        else:
            S[R("t")] = f"={P('t')}+1"
            S[R("cm0")] = f"={P('cm0')}*(1+{I('g_cm')})"
            S[R("ic0")] = f"={P('ic0')}*(1+{I('g_ic')})"
            S[R("te0")] = f"={P('te0')}*(1+{I('g_te')})"
            S[R("a")] = f"={I('a27')}+({I('a32_'+s)}-{I('a27')})*({R('t')}-1)/5"
            S[R("acm")] = f"={R('a')}*{I('k_cm')}"
            S[R("n")] = f"={I('n27')}+({I('n32_'+s)}-{I('n27')})*({R('t')}-1)/5"
            S[R("d")] = f"={I('d27')}+({I('d32_'+s)}-{I('d27')})*({R('t')}-1)/5"
            S[R("u")] = f"={I('u27')}+({I('u32_'+s)}-{I('u27')})*({R('t')}-1)/5"
            S[R("eros")] = f"=(({R('ic0')}+{R('te0')})*{R('a')}+{R('cm0')}*{R('acm')})*(1-{I('r_'+s)})"
            S[R("dis")] = f"=({R('ic0')}+{R('te0')})*{R('d')}"
            S[R("incr")] = f"=({R('ic0')}+{R('te0')})*{R('n')}"
            S[R("m_incr")] = f"={R('cm0')}*{R('u')}"
            S[R("hc0")] = f"={P('hc0')}*(1+{I('hg')})"
            S[R("rate")] = f"={P('rate')}"
            S[R("hauto")] = f"={R('hc0')}*1000*{I('hrs')}*(({R('ic0')}+{R('te0')})*{R('a')}+{R('cm0')}*{R('acm')})/({R('cm0')}+{R('ic0')}+{R('te0')})/1000000"
            S[R("tasks")] = f"={R('hauto')}/{I('tlen')}"
            S[R("cps")] = f"={I('cps')}/{I('fxu')}*(1+{I('px_dec')})^MAX({R('t')}-1,0)"
            S[R("inf")] = f"={R('tasks')}*{R('cps')}"
            S[R("net")] = f"={R('incr')}-{R('eros')}-{R('dis')}+{R('m_incr')}-{R('inf')}"
            S[R("hc_ai")] = (f"={R('hc0')}*(1-{R('hauto')}*1000000/({R('hc0')}*1000*{I('hrs')})-{R('d')}*({R('ic0')}+{R('te0')})/({R('cm0')}+{R('ic0')}+{R('te0')}))"
                             f"+({R('incr')}+{R('m_incr')}*{I('c_u')})*1000000/({R('rate')}*{I('hrs')})/1000")
            S[R("seg_lr")] = f"={I('lr_rev')}/{I('fxu')}*(1+{I('lr_g')})^({R('t')}+0.25)"
        S[R("seg_cm")] = f"={R('cm0')}*(1-{R('acm')}*(1-{I('r_'+s)}))+{R('m_incr')}"
        S[R("seg_ic")] = f"={R('ic0')}*(1-{R('a')}*(1-{I('r_'+s)})-{R('d')}+{R('n')})"
        S[R("seg_te")] = f"={R('te0')}*(1-{R('a')}*(1-{I('r_'+s)})-{R('d')}+{R('n')})"
        S[R("rev")] = f"={R('seg_cm')}+{R('seg_ic')}+{R('seg_te')}"
        if y != "FY2026": S[R("core")] = f"={R('rev')}"
        S[R("nr")] = f"={R('rev')}+{R('seg_lr')}"
        S[R("pt")] = f"={R('rev')}*{I('pt_r')}"
        S[R("gross")] = f"={R('nr')}+{R('pt')}"
        S[R("chk1")] = f"=ROUND({R('seg_cm')}+{R('seg_ic')}+{R('seg_te')}+{R('seg_lr')}-{R('nr')},6)"
SEG_END = 4 + 3 * (len(SEGLAB) + 4)
S.cell(SEG_END, 1, "註：推論成本取 Tokenomics 市場價（有效牌價，美元，以 fxu 換歐元）；公司未揭露 token 量與代理任務量，每任務 token 取 Tokenomics 任務 5 值（類比）。三大業務占比為公司第三季揭露（四捨五入到百分點）；地區別淨營收見 Q 頁。LiveRamp 不套用 AI 參數，以自身成長率與利益率計。").font = BOLD

# ---------------- PL 頁
P = SH["PL"]
P["A1"] = "損益表：公司以淨營收管理（營收＝淨營收＋代墊）；淨營收依三大業務（Connected Media、Intelligent Creativity、Technology）＋LiveRamp 呈現。EUR M；IFRS。"
P["A2"] = ("FY2024A–FY2025A 取自 Q 頁；FY2026E＝上半年實績＋下半年估計：下半年淨營收＝第三季實績＋第四季估計（＋LiveRamp 兩個月），人事成本率＝2025 下半年比率＋上半年同比變動，折舊率＝2025 下半年比率，"
           "其他營業費用為下半年營業利潤率（2025 下半年＋om_h2d）倒推的餘數；FY2027E 起人事成本隨 AI 前淨營收扣自動化節省（cs）與流失、加新服務與 Connected Media 增量（強度 c_u），其他營業費用與折舊按 FY2026 核心淨營收比率；LiveRamp 以自身利益率計。")
PLB = ["core", "lrr", "nr", "ptr", "rev", "sal", "oox", "ptc", "dep", "lrc", "om", "am", "imp", "ebit", "ebita", "nopat", "da", "capex", "lease", "dwc", "acq", "fcff", "oth", "ebt", "taxx", "ni", "nci", "ni_own", "shs", "eps", "cfin", "gate"]
PLL = {"core": "核心淨營收（三大業務）", "lrr": "LiveRamp 淨營收", "nr": "淨營收（net revenue）", "ptr": "代墊營收（pass-through）", "rev": "營收",
       "sal": "人事與自由工作者成本（含重組；扣自動化節省）", "oox": "其他營業費用（不含代墊）", "ptc": "代墊成本（轉嫁，零毛利）", "dep": "折舊攤銷（不含收購無形資產；含使用權資產）",
       "lrc": "LiveRamp 營業成本與費用", "om": "營業利潤（operating margin；公司口徑）", "am": "收購無形資產攤銷", "imp": "減損與非經常損益（淨額）",
       "ebit": "營業利益", "ebita": "EBITA（營業利益＋收購無形資產攤銷）", "nopat": "NOPAT（營業利益×(1−稅率)；股票薪酬已在費用內，不加回）",
       "da": "折舊與攤銷（含使用權資產與收購無形資產）", "capex": "資本支出", "lease": "租賃付款（本金＋利息）", "dwc": "營運資金增加", "acq": "併購現金（FY2026 含 LiveRamp 企業價值）",
       "fcff": "無槓桿自由現金流 FCFF（NOPAT＋折舊攤銷−資本支出−租賃付款−營運資金增加−併購）", "oth": "財務收支與權益法淨額", "ebt": "稅前利益", "taxx": "所得稅",
       "ni": "淨利（含非控制權益）", "nci": "非控制權益", "ni_own": "歸屬母公司淨利", "shs": "稀釋股數（M）", "eps": "EPS（IFRS 稀釋，歐元）", "cfin": "現金財務收支（財務收支與權益法淨額，扣回租賃利息〔租賃付款已在 FCFF 扣〕與 earn-out 重估、權益法等非現金項）",
       "gate": "收支（FCFF＋稅後現金財務收支−股利）"}
PR = {}
BASE0 = 70
H2NR25 = f"({QH('nr','FY2025')}-{I('h1_nr25')})"
SALH2 = f"(({QH('sal','FY2025')}-{I('h1_sal25')})/{H2NR25}+{I('h1_sal')}/{I('h1_nr')}-{I('h1_sal25')}/{I('h1_nr25')})"
DEPH2 = f"(({QH('dep','FY2025')}-{I('h1_dep25')})/{H2NR25})"
OMH2 = f"(({QH('om','FY2025')}-{I('h1_om25')})/{H2NR25}+{I('om_h2d')})"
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
            P[R("core")] = f"={QH('nr', y)}"; P[R("lrr")] = 0; P[R("nr")] = f"={QH('nr', y)}"; P[R("ptr")] = f"={QH('pt', y)}"; P[R("rev")] = f"={QH('rev', y)}"
            P[R("sal")] = f"={QH('sal', y)}"; P[R("oox")] = f"={QH('oox', y)}"; P[R("ptc")] = f"={QH('pt', y)}"; P[R("dep")] = f"={QH('dep', y)}"; P[R("lrc")] = 0
            P[R("om")] = f"={R('nr')}-{R('sal')}-{R('oox')}-{R('dep')}-{R('lrc')}"
            P[R("am")] = f"={QH('am', y)}"; P[R("imp")] = f"={QH('imp', y)}-{QH('nc', y)}"
            P[R("ebit")] = f"={R('om')}-{R('am')}-{R('imp')}"; P[R("ebita")] = f"={R('ebit')}+{R('am')}"
            P[R("da")] = f"={R('dep')}+{R('am')}"; P[R("capex")] = f"={QH('capex', y)}"; P[R("lease")] = f"={QH('lease', y)}"; P[R("acq")] = f"={QH('acq', y)}"
            P[R("oth")] = f"={QH('fin', y)}+{QH('assoc', y)}"; P[R("ebt")] = f"={R('ebit')}+{R('oth')}"; P[R("taxx")] = f"={QH('tax', y)}"
            P[R("ni")] = f"={QH('ni_all', y)}"; P[R("nci")] = f"={QH('ni_all', y)}-{QH('ni', y)}"; P[R("ni_own")] = f"={QH('ni', y)}"
            P[R("shs")] = f"={QH('sh', y)}"; P[R("eps")] = f"={QH('eps', y)}"
            continue
        P[R("core")] = f"=Seg!{c}{sr['rev']}"
        P[R("lrr")] = f"=Seg!{c}{sr['seg_lr']}"
        P[R("nr")] = f"={R('core')}+{R('lrr')}"
        P[R("ptr")] = f"=Seg!{c}{sr['pt']}"
        P[R("rev")] = f"={R('nr')}+{R('ptr')}"
        P[R("ptc")] = f"={R('ptr')}"
        P[R("lrc")] = f"={R('lrr')}*(1-{I('lr_om')})"
        if y == "FY2026":
            H2 = f"({R('core')}-{I('h1_nr')})"
            P[R("sal")] = f"={I('h1_sal')}+{H2}*{SALH2}"
            P[R("dep")] = f"={I('h1_dep')}+{H2}*{DEPH2}"
            P[R("oox")] = f"={I('h1_oox')}+{H2}*(1-{OMH2})-{H2}*{SALH2}-{H2}*{DEPH2}"
            P[R("am")] = f"={I('am_h1')}*2+{I('lr_am')}*{I('lr_m26')}/12"
            P[R("imp")] = f"={I('h1_imp')}"
        else:
            E = lambda k: f"$E${rows[k]}"
            SALR = f"({E('sal')}/{E('core')})"
            sv = f"Seg!{c}"
            P[R("sal")] = (f"={SALR}*({sv}{sr['cm0']}*(1-{I('cs')}*{sv}{sr['acm']})+({sv}{sr['ic0']}+{sv}{sr['te0']})*(1-{I('cs')}*{sv}{sr['a']}-{sv}{sr['d']})"
                           f"+{sv}{sr['incr']}+{I('c_u')}*{sv}{sr['m_incr']})")
            P[R("oox")] = f"={R('core')}*({E('oox')}/{E('core')}+{I('oo_dr')}*Seg!{c}{sr['t']})"
            P[R("dep")] = f"={R('core')}*{E('dep')}/{E('core')}"
            P[R("am")] = f"={I('am_run')}+{I('lr_am')}"
            P[R("imp")] = "=0"
        P[R("om")] = f"={R('nr')}-{R('sal')}-{R('oox')}-{R('dep')}-{R('lrc')}"
        P[R("ebit")] = f"={R('om')}-{R('am')}-{R('imp')}"
        P[R("ebita")] = f"={R('ebit')}+{R('am')}"
        P[R("nopat")] = f"=MAX(0,{R('ebit')})*(1-{I('tax')})+MIN(0,{R('ebit')})"
        P[R("da")] = f"={R('dep')}+{R('am')}"
        P[R("capex")] = f"={R('nr')}*{I('capex_pct')}"
        P[R("lease")] = f"={R('core')}*{I('lease_pct')}"
        P[R("dwc")] = f"=(1-{I('wc_h2r')})*{I('h1_wc')}" if y == "FY2026" else f"={I('wc_k')}*({R('rev')}-{Pv('rev')})"
        P[R("acq")] = f"={I('h1_acq')}+{I('acq_h2')}+{I('lr_ev')}/{I('fxu')}" if y == "FY2026" else f"={I('acq_run')}"
        P[R("fcff")] = f"={R('nopat')}+{R('da')}-{R('capex')}-{R('lease')}-{R('dwc')}-{R('acq')}"
        P[R("oth")] = f"={I('h1_fin')}+{I('h1_assoc')}+{I('h2_fin')}" if y == "FY2026" else f"={I('oth_net')}"
        P[R("ebt")] = f"={R('ebit')}+{R('oth')}"
        P[R("taxx")] = f"={I('h1_tax')}+MAX(0,{R('ebt')}-{Q9('h_ebt')})*{I('tax')}" if y == "FY2026" else f"=MAX(0,{R('ebt')})*{I('tax')}"
        P[R("ni")] = f"={R('ebt')}-{R('taxx')}"
        P[R("nci")] = f"={R('ni')}*{I('nci_pct')}"; P[R("ni_own")] = f"={R('ni')}-{R('nci')}"
        P[R("shs")] = f"={I('sh26')}" if y == "FY2026" else f"={Pv('shs')}*(1-{I('bb')})"
        P[R("eps")] = f"={R('ni_own')}/{R('shs')}"
        P[R("cfin")] = (f"={R('oth')}+{R('lease')}*{I('li_pct')}-{I('eo26')}-{I('h1_assoc')}" if y == "FY2026" else f"={R('oth')}+{R('lease')}*{I('li_pct')}")
        P[R("gate")] = f"={R('fcff')}+{R('cfin')}*(1-{I('tax')})-{I('dps')}*{R('shs')}"
    for y in HIST:   # 歷史年度 NOPAT／FCFF 只作參考
        c = YC[y]
        P[f"{c}{rows['nopat']}"] = f"=MAX(0,{c}{rows['ebit']})*(1-{I('tax')})"
        P[f"{c}{rows['dwc']}"] = "—"; P[f"{c}{rows['fcff']}"] = "—"; P[f"{c}{rows['cfin']}"] = "—"; P[f"{c}{rows['gate']}"] = "—"
PL_END = BASE0 + 3 * (len(PLB) + 4)
b = PR["B"]
STD = ["營收", "營收年增率", "營業成本", "毛利", "毛利率", "營業費用", "營業利益", "營業利益率", "其他收入", "稅前利益", "所得稅", "稅後淨利", "淨利率", "EPS（IFRS 稀釋，歐元）", "淨利年增率"]
P.cell(4, 1, "標準損益表（IFRS；EUR M，EPS 為歐元；情境 B）：FY2024A–FY2025A 實績、FY2026E–FY2032E 預測；營業成本＝人事＋代墊＋LiveRamp 營業成本；營業費用＝其他營業費用＋折舊攤銷＋收購攤銷＋減損與非經常").font = BOLD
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
    P[f"{c}{STR['營業成本']}"] = f"={ref('sal')}+{ref('ptc')}+{ref('lrc')}"; P[f"{c}{STR['毛利']}"] = f"={c}{STR['營收']}-{c}{STR['營業成本']}"
    P[f"{c}{STR['毛利率']}"] = f"={c}{STR['毛利']}/{c}{STR['營收']}"
    P[f"{c}{STR['營業費用']}"] = f"={c}{STR['毛利']}-{ref('ebit')}"; P[f"{c}{STR['營業利益']}"] = f"={ref('ebit')}"
    P[f"{c}{STR['營業利益率']}"] = f"={c}{STR['營業利益']}/{c}{STR['營收']}"
    P[f"{c}{STR['其他收入']}"] = f"={ref('oth')}"; P[f"{c}{STR['稅前利益']}"] = f"={ref('ebt')}"; P[f"{c}{STR['所得稅']}"] = f"={ref('taxx')}"
    P[f"{c}{STR['稅後淨利']}"] = f"={ref('ni_own')}"; P[f"{c}{STR['淨利率']}"] = f"={c}{STR['稅後淨利']}/{c}{STR['營收']}"
    P[f"{c}{STR['EPS（IFRS 稀釋，歐元）']}"] = f"={ref('eps')}"
    P[f"{c}{STR['淨利年增率']}"] = f"={c}{STR['稅後淨利']}/{p}{STR['稅後淨利']}-1" if y != "FY2024" else "未找到"
P.cell(STR["淨利年增率"] + 1, 1, "營業利益率以營收（含代墊）為分母；公司口徑的營業利潤率以淨營收為分母，見下方「營業利潤率（淨營收口徑）」列。FY2024 年增率需 FY2023 同口徑資料，本表未列（未找到）。")
OMR = STR["淨利年增率"] + 2
P.cell(OMR, 1, "營業利潤率（分母為 net revenue；公司指引口徑）")
for y, c in YC.items(): P[f"{c}{OMR}"] = f"={c}{b['om']}/{c}{b['nr']}"
P.cell(23, 1, "營收依業務（情境 B；三大業務為公司第三季揭露的淨營收占比分配，LiveRamp 2026-11 併入；代墊為零毛利轉嫁）").font = BOLD
SEGP = {"營收：Connected Media": "seg_cm", "營收：Intelligent Creativity": "seg_ic", "營收：Technology": "seg_te", "營收：LiveRamp": "seg_lr", "營收：代墊（pass-through）": "pt", "營收合計（單一報告分部）": None}
SPR = {}
for i, (lab, k) in enumerate(SEGP.items()):
    rw = 24 + i; SPR[lab] = rw; P.cell(rw, 1, lab)
    for y, c in YC.items():
        if y in HIST:
            if lab.startswith("營收合計"): P[f"{c}{rw}"] = f"={QH('rev', y)}"
            else: P[f"{c}{rw}"] = "—"
            continue
        if k: P[f"{c}{rw}"] = f"=Seg!{c}{SR['B'][k]}"
        else: P[f"{c}{rw}"] = f"=SUM({c}{rw-5}:{c}{rw-1})"
CK = 24 + len(SEGP) + 1
P.cell(CK - 1, 1, "對帳（應為 0）").font = BOLD
CHKL = ["檢查：業務營收合計 − 合併營收", "檢查：業務營收合計 − 公司揭露合併營收（歷史年度）", "檢查：營收 − 營業成本 − 營業費用 − 營業利益", "檢查：三情境業務合計 − 淨營收"]
for i, l in enumerate(CHKL): P.cell(CK + i, 1, l)
for y, c in YC.items():
    P[f"{c}{CK}"] = f"=ROUND({c}{SPR['營收合計（單一報告分部）']}-{c}{STR['營收']},6)"
    P[f"{c}{CK+1}"] = f"=ROUND({c}{SPR['營收合計（單一報告分部）']}-{QH('rev', y)},6)" if y in HIST else 0
    P[f"{c}{CK+2}"] = f"=ROUND({c}{STR['營收']}-{c}{STR['營業成本']}-{c}{STR['營業費用']}-{c}{STR['營業利益']},6)"
    P[f"{c}{CK+3}"] = 0 if y in HIST else "=MAX(" + ",".join(f"ABS(Seg!{c}{SR[s]['chk1']})" for s in "ABC") + ")"
P.cell(CK + 5, 1, "註：Publicis 揭露淨營收依地區（北美、歐洲、亞太、中東與非洲、拉丁美洲；見 Q 頁）與三大業務占比（Connected Media、Intelligent Creativity、Technology）；本模型以三大業務呈現，因為 AI 影響的路徑依業務而不同。FY2024–FY2025 業務別金額未揭露（只揭露占比），本表歷史年度只列合計、不回填各子列（代墊歷史值見上方損益表）；預估年度三大業務金額依第三季占比分攤（Derived）。")

# ---------------- DCF 頁
Dp = SH["DCF"]
Dp["A1"] = "DCF（FCFF 標準規格）：FY2026E～FY2032E；永續價值＝（NOPAT − 稅後租賃利息）(FY2033)×(1−g÷RONIC)÷(WACC−g)；期中折現。現金流自資產負債表日（2026-06-30）起算：FY2026 只計全年 FCFF 減上半年已實現（In 頁 h1_*；含營運資金季節性流出 2,089；下半年回流比例 wc_h2r 基準 100%），下半年含 LiveRamp 收購價款；折現到股價基準日；三情境各算一次。"
Dp["A2"] = "WACC 由 Val 頁推出（讀 In 頁基準欄）。年度起訖日：FY(y)＝y-01-01～y-12-31。租賃：FCFF 扣租賃付款（本金＋利息），租賃負債不列債務。"
DR = {}
KEYS = ["start", "end", "fcff", "ytd", "frac", "t", "df", "pv"]
KLAB = ["年度起日", "年度迄日", "FCFF（全年）", "資產負債表日前已實現 FCFF（同口徑：營業現金流−股份基礎給付−資本支出−租賃付款−併購；只在資產負債表日落在該年度內時）", "計入比例（資產負債表日之後；只用於折現時點與跨年判斷）", "折現時點（年；自股價基準日到期中）", "折現因子", "現值"]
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
        Dp[f"{c}{DR[s]['ytd']}"] = f"=IF(AND({I('bs_date')}>={st},{I('bs_date')}<{en}),{I('h1_ocf')}-{I('h1_sbc')}-{I('h1_capex')}-{I('h1_lease')}-{I('h1_acq')},0)"
        fr = f"{c}{DR[s]['frac']}"
        Dp[f"{c}{DR[s]['pv']}"] = f"=IF(AND({fr}>0,{fr}<1),{c}{DR[s]['fcff']}-{c}{DR[s]['ytd']},{c}{DR[s]['fcff']}*{fr})*{c}{DR[s]['df']}"
    Dp.cell(DR[s]["pv"] + 1, 1, f"情境 {s}｜永續價值折現時點（年；FY2032 年底）"); Dp[f"K{DR[s]['pv']+1}"] = f"=(K{DR[s]['end']}-{I('px_date')})/365"
    Dp.cell(DR[s]["pv"] + 2, 1, f"情境 {s}｜檢查：FCFF 各列加總（NOPAT＋折舊攤銷−資本支出−租賃−營運資金增加−併購）−FCFF（應為 0）")
    for y in FC:
        c = YC[y]
        Dp[f"{c}{DR[s]['pv']+2}"] = f"=ROUND({c}{DR[s]['fcff']}-(PL!{c}{PR[s]['nopat']}+PL!{c}{PR[s]['da']}-PL!{c}{PR[s]['capex']}-PL!{c}{PR[s]['lease']}-PL!{c}{PR[s]['dwc']}-PL!{c}{PR[s]['acq']}),6)"
GATE = 4 + 3 * 11 + 1
Dp.cell(GATE, 1, "收支關卡：自由現金流扣稅後財務收支與股利（FY2026–FY2030 五年合計；FY2026 含 LiveRamp 收購價款；EUR M；欄 B／C／D＝情境 A／B／C）")
for col, s in zip("BCD", "ABC"):
    Dp[f"{col}{GATE}"] = f"=SUM(PL!E{PR[s]['gate']}:I{PR[s]['gate']})"
Dp.cell(GATE + 1, 1, "檢查：收支關卡 B − 逐年加總（應為 0）"); Dp[f"B{GATE+1}"] = f"=ROUND(C{GATE}-(PL!E{PR['B']['gate']}+PL!F{PR['B']['gate']}+PL!G{PR['B']['gate']}+PL!H{PR['B']['gate']}+PL!I{PR['B']['gate']}),6)"
Dp.cell(GATE + 2, 1, "對照：FY2027–FY2030 四年合計（不含 LiveRamp 收購年；情境 B）"); Dp[f"B{GATE+2}"] = f"=SUM(PL!F{PR['B']['gate']}:I{PR['B']['gate']})"
Dp.cell(GATE + 3, 1, "終值自洽檢查（DCF 標準規格 v1.1.4；情境 B）").font = BOLD
TVC = GATE + 4

RCR_REV27, RCR_OM27 = 5, 6
# ---------------- Val 頁
V = SH["Val"]
VR = {}
vrows = ["intro", "hint", "blank0", "cap", "px", "px_date", "tp_date", "dcf_tp", "comp_tp", "tp", "up", "valr", "gate", "rec", "tp_ref", "sp1", "wh", "ke", "kd", "kdat", "wacc", "ronic", "g", "emkt", "dmkt", "ewt",
         "sp2", "ndh", "cashx", "ndebt", "nciv", "divv", "pensv", "assocv", "netcash", "oncfav", "sh_dil", "sh", "dps", "sp3", "sumh", "pvx", "tvpv", "ev", "eq", "vps0", "dcf12", "tvsh", "sp4", "ch", "ttm_rev", "mult", "ev_c", "comp12", "ref1",
         "sp8", "g3h", "g3_dcf", "g3_ev", "g3_rate", "g3_rev", "g3_om", "g3_flag", "sp7", "gaph", "gap", "gap_t", "gap_m", "gap_sbc", "gap_lev", "ownh", "own_ev", "own_mult", "own_ps", "own_ratio", "rerate", "sp5", "scenh", "wa", "wb", "wc", "chk_w",
         "sp6", "stale_rf",
         "sp10", "psh", "ps1", "ps2", "ps3", "ps4", "ps_med", "ps_n", "ps_note",
         "sp9", "sbch", "sbc_pv", "sbc_tv", "sbc_ev", "sbc_vps", "sbc_dcf12", "sbc_cmp", "sbc_w", "sbc_note", "sp11", "cm_be"]
for i, k in enumerate(vrows): VR[k] = 1 + i
V.cell(VR["intro"], 1, "估值：DCF（FCFF）與 Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 基本股數）加權；目標價為 12 個月後（股價基準日＋12 個月）。三情境 25／50／25。上檔空間不是年化報酬。")
V.cell(VR["hint"], 1, "同業 4 家（Omnicom、WPP、Dentsu、Havas；名單在看結果前依「全球廣告控股公司」定好，少於 8 家，不做迴歸）；P/S 分母皆為毛額營收（含代墊），各家毛額對淨營收的差距不同，口徑只近似可比。rel_mult：" + RM_TXT + "（承重輸入，見 In 頁 cm_adj；評等分界見本頁「評等分界」列）。")
V.cell(VR["cap"], 1, "結論（情境加權）").font = BOLD


def vrow(k, label, b=None, c=None, d=None, e=None):
    r_ = VR[k]; V.cell(r_, 1, label)
    for col, v in zip("BCDE", (b, c, d, e)):
        if v is not None: V[f"{col}{r_}"] = v


wr = lambda s: I("tp_w" + s)
vrow("px", "現價（EUR）", f"={I('px')}")
vrow("px_date", "股價基準日", f"={I('px_date')}"); V[f"B{VR['px_date']}"].number_format = "yyyy-mm-dd"
vrow("tp_date", "目標時點（股價基準日＋12 個月）", f"=EDATE({I('px_date')},12)"); V[f"B{VR['tp_date']}"].number_format = "yyyy-mm-dd"
vrow("dcf_tp", "DCF 目標價（情境加權；EUR）", f"={wr('A')}*C{VR['dcf12']}+{wr('B')}*D{VR['dcf12']}+{wr('C')}*E{VR['dcf12']}")
vrow("comp_tp", "Comparable 目標價（P/S 主腿；情境加權；EUR）", f"={wr('A')}*C{VR['comp12']}+{wr('B')}*D{VR['comp12']}+{wr('C')}*E{VR['comp12']}")
vrow("tp", "加權目標價（DCF 與 Comparable 加權；EUR）", f"={I('w_dcf')}*B{VR['dcf_tp']}+(1-{I('w_dcf')})*B{VR['comp_tp']}")
vrow("up", "上檔空間（相對現價）", f"=B{VR['tp']}/B{VR['px']}-1")
tier = lambda u: f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'
vrow("valr", "估值評等（DCF 與 Comparable 加權，只看上檔空間）", "=" + tier(f"B{VR['up']}"))
vrow("gate", "入不敷出判定用：基準情境 FY2026–FY2030 收支合計（EUR M）", f"=DCF!C{GATE}")
vrow("rec", "投資建議", f'=IF(AND(B{VR["gate"]}<0,OR(B{VR["valr"]}="買進",B{VR["valr"]}="強力買進")),"收支不足",B{VR["valr"]})')
vrow("tp_ref", "只看 Comparable 的目標價（上檔空間見右）", f"=B{VR['comp_tp']}", f"=B{VR['comp_tp']}/B{VR['px']}-1")
V.cell(VR["wh"], 1, "折現率（DCF）").font = BOLD
vrow("ke", "股權成本 ke（rf＋β×ERP；β＝Blume 調整＝0.67×原始＋0.33）", f"={I('rf')}+(0.67*{I('beta_raw')}+0.33)*{I('erp')}")
vrow("kd", "稅前債務成本（rf＋利差）", f"={I('rf')}+{I('kd_sp')}")
vrow("kdat", "稅後債務成本", f"=B{VR['kd']}*(1-{I('tax')})")
vrow("emkt", "股權市值（EUR M；評價股數 × 現價）", f"={I('px')}*B{VR['sh']}")
vrow("dmkt", "金融負債（EUR M；不含租賃）", f"={I('debt')}")
vrow("ewt", "股權權重", f"=B{VR['emkt']}/(B{VR['emkt']}+B{VR['dmkt']})")
vrow("wacc", "WACC", f"=B{VR['ewt']}*B{VR['ke']}+(1-B{VR['ewt']})*B{VR['kdat']}")
vrow("ronic", "RONIC（＝WACC＋利差）", f"=B{VR['wacc']}+{I('ronic_sp')}")
vrow("g", "永續成長率", f"={I('g_tv')}")
V.cell(VR["ndh"], 1, "淨現金（2026-06-30 資產負債表；EUR M；金融負債為公司毛債務口徑，含衍生性工具與 earn-out／買斷承諾〔H1 簡報列 550〕，不另扣；不含租賃負債 2,142〔FCFF 已扣租賃付款〕；扣 7 月發放的 FY2025 股利、加權益法投資；現金為季節性低點，DCF 的 FY2026 下半年含營運資金回流與 LiveRamp 價款）").font = BOLD
vrow("cashx", "現金及約當現金", f"={I('cash')}")
vrow("ndebt", "金融負債", f"={I('debt')}")
vrow("nciv", "非控制權益（帳面；自股權價值扣除）", f"={I('nci')}")
vrow("divv", "減：FY2025 股利（2026-07 發放，資產負債表日後付現）", f"={I('div_h2')}")
vrow("pensv", "減：退休金與其他長期福利負債（稅後）", f"={I('pens')}*(1-{I('tax')})")
vrow("assocv", "加：權益法投資帳面值（權益法損益不在 FCFF 內）", f"={I('assoc_bs')}")
vrow("netcash", "淨現金減非控制權益、股利、退休金，加權益法投資（負值＝淨債務）", f"=B{VR['cashx']}-B{VR['ndebt']}-B{VR['nciv']}-B{VR['divv']}-B{VR['pensv']}+B{VR['assocv']}")
vrow("oncfav", "對照（不計入）：其他非流動金融資產（EUR M；年報附註 16：創投投資、租賃押金、關聯企業貸款、轉租應收、退休金盈餘，多與營運相連）；C 欄＝若計入，評價日每股價值增加（EUR）", f"={I('oncfa')}", f"=B{VR['oncfav']}/B{VR['sh']}")
vrow("sh_dil", "稀釋股（績效與免費配股計畫；M）", f"={I('sh_dil')}")
vrow("sh", "評價股數（M；流通＋稀釋股）", f"={I('sh_basic')}+B{VR['sh_dil']}")
vrow("dps", "期間股利（EUR/股；持有期間）", f"={I('dps')}")
V.cell(VR["sumh"], 1, "DCF 彙總（三情境）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sumh']}"] = lab
for si, s in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s]["pv"]
    V[f"{col}{VR['pvx']}"] = f"=SUM(DCF!E{pvr}:K{pvr})"
    # IFRS 16：租賃負債不列債務，營業利益只含使用權資產折舊，終值要另扣稅後租賃利息（預測期 FCFF 已扣全額租賃付款）；2026-12-24
    V[f"{col}{VR['tvpv']}"] = f"=(PL!K{PR[s]['nopat']}-PL!K{PR[s]['lease']}*{I('li_pct')}*(1-{I('tax')}))*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{pvr+1}"
    V[f"{col}{VR['ev']}"] = f"={col}{VR['pvx']}+{col}{VR['tvpv']}"
    V[f"{col}{VR['eq']}"] = f"={col}{VR['ev']}+$B${VR['netcash']}"
    V[f"{col}{VR['vps0']}"] = f"={col}{VR['eq']}/$B${VR['sh']}"
    V[f"{col}{VR['dcf12']}"] = f"={col}{VR['vps0']}*(1+$B${VR['ke']})-$B${VR['dps']}"
    V[f"{col}{VR['tvsh']}"] = f"={col}{VR['tvpv']}/{col}{VR['ev']}"
    w = f"MIN(1,(DCF!$E${DR[s]['end']}-{I('px_date')})/365)"
    V[f"{col}{VR['ttm_rev']}"] = f"={w}*PL!E{PR[s]['rev']}+(1-{w})*PL!F{PR[s]['rev']}"
    V[f"{col}{VR['mult']}"] = f"=$B${VR['ps_med']}*{I('cm_adj')}"
    V[f"{col}{VR['ev_c']}"] = f"={col}{VR['ttm_rev']}*{col}{VR['mult']}"   # 規格第 5 節第 2 條：市值型 P/S 不扣非控制權益
    V[f"{col}{VR['comp12']}"] = f"={col}{VR['ev_c']}/{I('sh_basic')}"   # 規格第 5 節第 1 條：除以基本流通股數
    V[f"{col}{VR['ref1']}"] = f"=({col}{VR['ttm_rev']}*$B${VR['ps_med']}*$B${VR['own_ratio']})/{I('sh_basic')}"
    V[f"{col}{VR['wb']}"] = f"={I('w_dcf')}*{col}{VR['dcf12']}+(1-{I('w_dcf')})*{col}{VR['comp12']}"
    V[f"{col}{VR['wc']}"] = f"={col}{VR['wb']}/$B${VR['px']}-1"
vrow("pvx", "明確期 FCFF 現值（EUR M）"); vrow("tvpv", "永續價值現值（EUR M）"); vrow("ev", "企業價值 EV（EUR M）"); vrow("eq", "股權價值（EV＋淨現金減非控制權益；EUR M）")
vrow("vps0", "每股價值（評價日；EUR）"); vrow("dcf12", "DCF 情境目標價（12 個月後＝每股價值×(1+ke)−股利；EUR）"); vrow("tvsh", "永續價值占 EV 比例")
V.cell(VR["ch"], 1, "Comparable（P/S 主腿：同業中位 P/S × rel_mult × 目標日 TTM 營收 ÷ 基本股數）").font = BOLD
vrow("ttm_rev", "目標日 TTM 營收（EUR M；含代墊與 LiveRamp；FY2026 與 FY2027 依目標日窗口加權）"); vrow("mult", "套用 P/S（同業中位 P/S × rel_mult〔cm_adj，PS 讀數〕）"); vrow("ev_c", "Comparable 股權價值（P/S × 目標日 TTM 營收；已是母公司股東市值，不扣非控制權益；EUR M）"); vrow("comp12", "Comparable 情境目標價（P/S 主腿；EUR；股權價值÷基本流通股數）")
vrow("ref1", "對照（不進加權）：同業中位 P/S × 本公司現行 P/S 相對值（EUR）")
V.cell(VR["gaph"], 1, "DCF 與 Comparable 落差分解（情境 B；每股 EUR；公式組成）").font = BOLD
vrow("gap", "落差：DCF 情境 B 目標價 − Comparable 情境 B 目標價", f"=D{VR['dcf12']}-D{VR['comp12']}")
vrow("gap_t", "其中時點：DCF 自評價日滾到 12 個月後（每股價值×ke−股利）", f"=D{VR['dcf12']}-D{VR['vps0']}")
vrow("gap_m", "其中倍數：評價日 DCF 每股價值 − Comparable 目標價（DCF 隱含的 P/S 對同業 P/S × rel_mult）", f"=D{VR['vps0']}-D{VR['comp12']}")
vrow("gap_sbc", "其中股票薪酬：兩法皆以已扣股票薪酬的營業利益為基礎", 0)
vrow("gap_lev", "其中槓桿：DCF 為企業價值加淨現金；P/S 為股權口徑（同業 P/S 已含各自槓桿）", 0)
V.cell(VR["ownh"], 1, "本公司現行倍數 ÷ 同業中位數與隱含重估（原則第 47 條）").font = BOLD
vrow("own_ev", "Publicis 現行企業價值（現價 × 評價股數 ＋ 金融負債 ＋ 非控制權益 − 現金；EUR M）", f"=B{VR['emkt']}+B{VR['dmkt']}+B{VR['nciv']}-B{VR['cashx']}")
vrow("own_mult", "Publicis 現行 EV ÷ FY2026E EBITA（情境 B）", f"=B{VR['own_ev']}/PL!E{PR['B']['ebita']}")
vrow("own_ps", "Publicis 現行 P/S（%s；市值 ÷ TTM 營收至 2026-09-30；股數取 2025-12-31 250.87M）" % PPF, OWN_PS)
vrow("own_ratio", "現行 P/S ÷ 同業中位 P/S", f"=B{VR['own_ps']}/B{VR['ps_med']}")
vrow("rerate", "若相對倍數由現行值回到 rel_mult 基準的隱含股價變動", f"={I('cm_adj')}/B{VR['own_ratio']}-1")
V.cell(VR["g3h"], 1, "合理性關卡（工作單 G3 第 3 條；發布前必查）").font = BOLD
vrow("g3_dcf", "DCF 目標價 ÷ 現價（小於 0.25 或大於 4 觸發）", f"=B{VR['dcf_tp']}/B{VR['px']}")
vrow("g3_ev", "三情境企業價值最小值（EUR M；負值觸發）", f"=MIN(C{VR['ev']}:E{VR['ev']})")
vrow("g3_rate", "估值評等為強力買進或強力放空（1＝觸發）", f'=IF(OR(B{VR["valr"]}="強力買進",B{VR["valr"]}="強力放空"),1,0)')
vrow("g3_rev", "FY2026 核心淨營收（情境 B）對指引推算區間中點差距（超過 10% 觸發）", f"=ABS(Recon!B{RCR_REV27}/AVERAGE(Recon!C{RCR_REV27}:D{RCR_REV27})-1)")
vrow("g3_om", "FY2026 營業利潤率（淨營收口徑）對指引區間中點差距（相對值，超過 10% 觸發）", f"=ABS(Recon!B{RCR_OM27}/AVERAGE(Recon!C{RCR_OM27}:D{RCR_OM27})-1)")
vrow("g3_flag", "合理性關卡是否觸發（1＝觸發）", f"=IF(OR(B{VR['g3_dcf']}<0.25,B{VR['g3_dcf']}>4,B{VR['g3_ev']}<0,B{VR['g3_rate']}=1,B{VR['g3_rev']}>0.1,B{VR['g3_om']}>0.1),1,0)")
V.cell(VR["scenh"], 1, "情境權重與加權").font = BOLD
vrow("wa", "情境權重 A／B／C", None, f"={wr('A')}", f"={wr('B')}", f"={wr('C')}")
vrow("wb", "情境加權目標價（各情境 DCF 與 Comparable 加權；EUR）"); vrow("wc", "各情境上檔空間")
vrow("chk_w", "檢查：情境加權目標價與加權目標價之差（應為 0）", f"=ROUND(ABS({wr('A')}*C{VR['wb']}+{wr('B')}*D{VR['wb']}+{wr('C')}*E{VR['wb']}-B{VR['tp']}),6)")
V.cell(VR["stale_rf"], 1, "rf 基準日與現價日相差（交易日；超過 2 個交易日標逾期）")
V[f"B{VR['stale_rf']}"] = f"=NETWORKDAYS(MIN({I('rf_date')},{I('px_date')}),MAX({I('rf_date')},{I('px_date')}))-1"
V[f"C{VR['stale_rf']}"] = f'=IF(B{VR["stale_rf"]}>2,"逾期","未逾期")'
V.cell(VR["psh"], 1, "同業 P/S（G14：software_ai/data/relmult_hist/out/%s；價格日 %s；市值＝收盤×股數，P/S＝市值÷TTM 毛額營收，各幣別自身口徑）" % (PPF, PP["as_of"])).font = BOLD
_STALE = {x.split("(")[0]: x.split("(")[1].rstrip(")") for x in PPC["stale"]}
_NAMES = {"OMC": "Omnicom（OMC；美元；含 IPG 2025-11-26 起）", "WPP_L": "WPP（倫敦普通股 WPP.L；便士）", "DENTSU": "Dentsu（4324.T；日圓）", "HAVAS": "Havas（HAVAS.AS；歐元）"}
for i, tk in enumerate(PPC["peers"]):
    rw = VR[f"ps{i+1}"]
    _d = datetime.date.fromisoformat(_STALE.get(tk, PP["as_of"]))
    V.cell(rw, 1, _NAMES[tk]); V.cell(rw, 2, PPC["peers"][tk]).font = BLUE; V.cell(rw, 3, _d).number_format = "yyyy-mm-dd"; V.cell(rw, 4, "%s（價格＝%s 收盤；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv；Derived）" % (PPF, PXF, PX.DATE))
    V.cell(rw, 5, f'=IF(NETWORKDAYS(MIN(C{rw},{I("px_date")}),MAX(C{rw},{I("px_date")}))-1>2,"逾期","")')
vrow("ps_med", "同業中位數 P/S（現價日同業 P/S；Sens 對照案可切換為資料庫最近一季中位）", f"=IF({I('ps_use_db')}=1,{I('ps_med_db')},MEDIAN(B{VR['ps1']}:B{VR['ps4']}))")
vrow("ps_n", "家數", f"=COUNT(B{VR['ps1']}:B{VR['ps4']})")
V.cell(VR["ps_note"], 1, "G14：同業 P/S 取 %s 現價日（逾期家數 %d／%d）；資料庫最近一季（%s）同業中位 %.2f（%d 家），現價日中位相對它 %+.1f%%。WPP 擇倫敦普通股（便士）並把 TTM 營收換成便士。Publicis 自身 P/S %.4f。rel_mult 取 geo_base（方法 %s，只有 PS 讀數，Derived）。未納入：Accenture Song（併在 Accenture 內，無單獨股價）、Stagwell、S4 Capital（收盤檔無代號）。" % (
    PP["as_of"], PPC["n_stale"], PPC["n_listed"], PPC["db_last_quarter"]["q"], PPC["db_last_quarter"]["median"], PPC["db_last_quarter"]["n_peers"], PPC["change_vs_db"] * 100, OWN_PS, RM_METHOD))

V.cell(VR["sbch"], 1, "股票薪酬加回 DCF 對照讀數（G5 第 3 條；只作對照，不進加權目標價；FCFF 與永續價值的營業利潤基礎各加回股票薪酬＝營收 × 股票薪酬占營收）").font = BOLD
for col, lab in zip("CDE", ("情境 A", "情境 B", "情境 C")): V[f"{col}{VR['sbch']}"] = lab
for si, s_ in enumerate("ABC"):
    col = "CDE"[si]; pvr = DR[s_]["pv"]
    terms_ = "+".join(f"PL!{YC[y]}{PR[s_]['rev']}*DCF!{YC[y]}{DR[s_]['frac']}*DCF!{YC[y]}{DR[s_]['df']}" for y in FC)
    V[f"{col}{VR['sbc_pv']}"] = f"={I('sbc_pct')}*({terms_})"
    V[f"{col}{VR['sbc_tv']}"] = f"={I('sbc_pct')}*PL!K{PR[s_]['rev']}*(1+$B${VR['g']})*(1-$B${VR['g']}/$B${VR['ronic']})/($B${VR['wacc']}-$B${VR['g']})/(1+$B${VR['wacc']})^DCF!K{pvr+1}"
    V[f"{col}{VR['sbc_ev']}"] = f"={col}{VR['ev']}+{col}{VR['sbc_pv']}+{col}{VR['sbc_tv']}"
    V[f"{col}{VR['sbc_vps']}"] = f"=({col}{VR['sbc_ev']}+$B${VR['netcash']})/$B${VR['sh']}"
    V[f"{col}{VR['sbc_dcf12']}"] = f"={col}{VR['sbc_vps']}*(1+$B${VR['ke']})-$B${VR['dps']}"
vrow("sbc_pv", "加回股票薪酬：明確期現值（EUR M）"); vrow("sbc_tv", "加回股票薪酬：永續價值現值（EUR M）"); vrow("sbc_ev", "企業價值（股票薪酬加回；EUR M）")
vrow("sbc_vps", "每股價值（股票薪酬加回；評價日；EUR）")
vrow("sbc_dcf12", "DCF（股票薪酬加回）情境目標價（EUR；12 個月後）", f"={wr('A')}*C{VR['sbc_dcf12']}+{wr('B')}*D{VR['sbc_dcf12']}+{wr('C')}*E{VR['sbc_dcf12']}")
vrow("sbc_cmp", "對照：DCF（股票薪酬加回；情境加權）相對標準 DCF 目標價的差距", f"=B{VR['sbc_dcf12']}/B{VR['dcf_tp']}-1")
vrow("sbc_w", "對照：若 DCF 改用加回讀數，加權目標價（EUR）與上檔空間", f"={I('w_dcf')}*B{VR['sbc_dcf12']}+(1-{I('w_dcf')})*B{VR['comp_tp']}", f"=B{VR['sbc_w']}/B{VR['px']}-1")
vrow("cm_be", "評等分界：加權上檔達 +25%（買進）所需的 Comparable 倍數調整係數 cm_adj（其他輸入不變；Comparable 對 cm_adj 為線性）",
     f"=((1.25*B{VR['px']}-{I('w_dcf')}*B{VR['dcf_tp']})/(1-{I('w_dcf')})*{I('sh_basic')})/(B{VR['ps_med']}*({wr('A')}*C{VR['ttm_rev']}+{wr('B')}*D{VR['ttm_rev']}+{wr('C')}*E{VR['ttm_rev']}))")
V.cell(VR["sbc_note"], 1, "標準 DCF 把股票薪酬當費用（營業利益已扣）；加回讀數未計入加回後的稀釋，因此高估，只作與標準讀數對照；不進加權目標價、不改評等。Publicis 股份基礎給付占營收約 0.5%，兩讀數差距小。")

for s in "ABC":
    for y in FC:
        c = YC[y]
        Dp[f"{c}{DR[s]['df']}"] = f"=1/(1+Val!$B${VR['wacc']})^{c}{DR[s]['t']}"
tv_rows = [("終值隱含 EV／FY2032（NOPAT − 稅後租賃利息）（倍）", f"=Val!D{VR['tvpv']}*(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1}/(PL!K{PR['B']['nopat']}-PL!K{PR['B']['lease']}*{I('li_pct')}*(1-{I('tax')}))"),
           ("規格公式值 (1+g)×(1−g÷RONIC)÷(WACC−g)（倍）", f"=(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})"),
           ("檢查：兩者之差（應為 0）", f"=ROUND(B{TVC}-B{TVC+1},6)"),
           ("終值隱含 FY2033 再投資率（g÷RONIC）", f"=Val!B{VR['g']}/Val!B{VR['ronic']}"),
           ("FY2032 FCFF ÷ NOPAT（明確期最後一年；延伸期終點再投資對照）", f"=PL!K{PR['B']['fcff']}/PL!K{PR['B']['nopat']}"),
           ("永續價值占 EV（情境 B）", f"=Val!D{VR['tvsh']}")]
for i, (lab, f) in enumerate(tv_rows):
    Dp.cell(TVC + i, 1, lab); Dp.cell(TVC + i, 2, f)
TV_END = TVC + len(tv_rows) - 1

# ---------------- RevDCF 頁
RD = SH["RevDCF"]
RV = {}
RD["A1"] = "反向 DCF：現價隱含什麼。以情境 B 路徑為底，兩個封閉解（DCF 對營業利益率與營收規模都是線性）；主導變數的整本重算反解在 Recon 第 4 節。"
RD["A2"] = "讀法：隱含值是「DCF 每股價值（評價日）＝現價」的點，不是評等門檻。營業利益率以營收（含代墊）為分母。"
rv_rows = [("lab", "項目"), ("v0", "情境 B 每股價值（評價日；EUR）"), ("px", "現價（EUR）"), ("gap", "現價與 DCF 每股價值之差（股權價值；EUR M）"),
           ("k_m", "營業利益率全期平移 1 個百分點對股權價值的影響（EUR M）"), ("d_m", "現價隱含的營業利益率平移（百分點）"), ("m_fy32", "情境 B FY2032E 營業利益率"), ("m_imp", "現價隱含的 FY2032 營業利益率"),
           ("ev0", "情境 B 企業價值（EUR M）"), ("ev_imp", "現價隱含的企業價值（EUR M）"), ("scale", "現價隱含的營收規模倍數（相對情境 B）"),
           ("mult_imp", "現價隱含的 P/S（目標日 TTM 營收；情境 B）"), ("mult_peer", "同業中位數 P/S"), ("ps", "說明：P/S 為股權口徑")]
for i, (k, lab) in enumerate(rv_rows): RV[k] = 4 + i; RD.cell(4 + i, 1, lab)
b_ = PR["B"]
RD[f"B{RV['v0']}"] = f"=Val!D{VR['vps0']}"; RD[f"B{RV['px']}"] = f"=Val!B{VR['px']}"
RD[f"B{RV['gap']}"] = f"=(B{RV['px']}-B{RV['v0']})*Val!B{VR['sh']}"
terms = "+".join(f"PL!{YC[y]}{b_['rev']}*DCF!{YC[y]}{DR['B']['frac']}*DCF!{YC[y]}{DR['B']['df']}" for y in FC)
RD[f"B{RV['k_m']}"] = f"=0.01*(1-{I('tax')})*(({terms})+PL!K{b_['rev']}*(1+Val!B{VR['g']})*(1-Val!B{VR['g']}/Val!B{VR['ronic']})/(Val!B{VR['wacc']}-Val!B{VR['g']})/(1+Val!B{VR['wacc']})^DCF!K{DR['B']['pv']+1})"
RD[f"B{RV['d_m']}"] = f"=B{RV['gap']}/B{RV['k_m']}"
RD[f"B{RV['m_fy32']}"] = f"=PL!K{STR['營業利益率']}"
RD[f"B{RV['m_imp']}"] = f"=B{RV['m_fy32']}+B{RV['d_m']}/100"
RD[f"B{RV['ev0']}"] = f"=Val!D{VR['ev']}"
RD[f"B{RV['ev_imp']}"] = f"=B{RV['px']}*Val!B{VR['sh']}-Val!B{VR['netcash']}"
RD[f"B{RV['scale']}"] = f"=B{RV['ev_imp']}/B{RV['ev0']}"
RD[f"B{RV['mult_imp']}"] = f"=B{RV['px']}*{I('sh_basic')}/Val!D{VR['ttm_rev']}"
RD[f"B{RV['mult_peer']}"] = f"=Val!B{VR['ps_med']}"
RD.cell(RV["ps"], 2, "—")

# ---------------- Recon 頁
Rc = SH["Recon"]
Rc["A1"] = "對帳：本模型 vs 公司指引與市場共識（共識與指引為 Interested-party；找不到者寫「未找到」）。Publicis 給淨營收有機成長、營業利潤率與營運資金前自由現金流指引；說明欄的數字由公式組字。"
RCR = {}
_core = f"Seg!E{SR['B']['rev']}"
rec_rows = [
 ("h1", "1. FY2026（情境 B）", None),
 ("g27", "核心淨營收報告成長率（本模型；指引欄＝有機成長指引）", (f"={_core}/{QH('nr','FY2025')}-1", f"={I('org_lo')}", f"={I('org_hi')}", f"=PL!E{b_['nr']}/{QH('nr','FY2025')}-1", "")),
 ("rev27", "核心淨營收（EUR M；指引欄＝FY2025 × (1＋有機指引＋前九月匯率與併購影響)）", (f"={_core}", f"={QH('nr','FY2025')}*(1+{I('org_lo')}+{I('fxacq9')})", f"={QH('nr','FY2025')}*(1+{I('org_hi')}+{I('fxacq9')})", f"={I('cons_nr26')}", "")),
 ("om27", "營業利潤率（淨營收口徑）", (f"=PL!E{OMR}", f"={I('om_g')}", f"={I('om_g')}+0.003", "未找到", "")),
 ("fcf27", "營運資金變動前自由現金流（EUR M；公司口徑）", (f"=PL!E{b_['fcff']}+PL!E{b_['dwc']}+PL!E{b_['acq']}+PL!E{b_['cfin']}*(1-{I('tax')})", f"={I('fcf_g')}", f"={I('fcf_g')}", "未找到", "")),
 ("tax27", "2026 上半年所得稅：帳面（本模型欄）對付現（指引低欄；公司自由現金流用付現稅）（EUR M）", (f"={I('h1_tax')}", f"={I('h1_taxpd')}", None, "未找到", "")),
 ("eps27", "IFRS 稀釋 EPS（EUR）", (f"=PL!E{STR['EPS（IFRS 稀釋，歐元）']}", None, None, f"={I('cons_eps26')}", "共識 7.87 為 StockAnalysis 預測頁平均（2026-10-14），多為 headline EPS（排除收購攤銷、減損等），與本模型 IFRS 不可比；FY2025 IFRS 6.52 對 headline 7.48")),
 ("capex27", "資本支出（EUR M）", (f"=PL!E{b_['capex']}", f"={I('h1_capex')}", None, "未找到", "指引低欄為上半年實績")),
 ("h2", "2. FY2027（情境 B）", None),
 ("nr28", "淨營收（EUR M；含 LiveRamp 全年）", (f"=PL!F{b_['nr']}", None, None, "未找到", "公司 2027–2028 目標：淨營收平均年增至少 +7%～+8%、headline EPS 年增 +8%～+10%（固定匯率；含併購；LiveRamp 宣布後上修，Interested-party）")),
 ("g28", "淨營收年增率（含 LiveRamp 併入效果）", (f"=PL!F{b_['nr']}/PL!E{b_['nr']}-1", 0.07, 0.08, "未找到", "指引欄為公司 2027–2028 平均年增目標（含併購、固定匯率），本模型不計新併購")),
 ("h3", "3. 賣方目標價（Interested-party）", None),
 ("tp1", "賣方平均目標價（EUR；本模型欄為加權目標價）", ("=Val!B%d" % VR["tp"], None, None, f"={I('cons_tp')}", "StockAnalysis 預測頁：16 家平均 114.38、中位 115、低 90、高 135，共識評等 Buy（2026-10-14；S&P Global）；個別賣方目標價未逐家列")),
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
Rc[f"F{RCR['g27']}"] = (f'="本模型核心淨營收報告成長 "&TEXT(B{RCR["g27"]},"0.0%")&"（含匯率與小型併購；第四季假設 "&TEXT({I("g4q")},"0%")&"），含 LiveRamp 兩個月為 "&TEXT(E{RCR["g27"]},"0.0%")&"（共識欄位置放含 LiveRamp 讀數）；公司指引為有機 +4.5%～+5%，前九月匯率＋併購 "&TEXT({I("fxacq9")},"0.0%")&"。"')
Rc[f"F{RCR['rev27']}"] = (f'="本模型 "&TEXT(B{RCR["rev27"]},"#,##0")&"；指引推算區間 "&TEXT(C{RCR["rev27"]},"#,##0")&"–"&TEXT(D{RCR["rev27"]},"#,##0")&"（FY2025 14,547 × 有機指引，加前九月匯率與併購影響）；StockAnalysis 共識 15.2B（2026-10-14；不含 LiveRamp）。"')
Rc[f"F{RCR['om27']}"] = (f'="本模型 FY2026 營業利潤率 "&TEXT(B{RCR["om27"]},"0.0%")&"（淨營收口徑，含 LiveRamp 兩個月）；指引「略高於 18.2%」，高欄 18.5% 為本模型對「略高」的解讀 [Assumed]。"')
Rc[f"F{RCR['fcf27']}"] = (f'="本模型近似＝FCFF＋營運資金增加＋併購＋稅後現金財務收支（PL 頁現金財務收支列：財務收支扣回租賃利息〔租賃付款已在 FCFF 內扣，不重複〕、earn-out 重估與權益法等非現金項）＝"&TEXT(B{RCR["fcf27"]},"#,##0")&"，比指引約 2,200 低 "&TEXT(1-B{RCR["fcf27"]}/C{RCR["fcf27"]},"0%")&"：其餘差在公司口徑自營業現金流起算，含股份基礎給付（上半年 "&TEXT({I("h1_sbc")},"0")&"）等非現金加回，以及付現稅與帳面稅的差（見下一列）；指引另以歐元兌美元 1.155 為基準。本模型 FCFF 不做這些加回（保守）。"')
Rc[f"F{RCR['tax27']}"] = (f'="上半年帳面所得稅 "&TEXT(B{RCR["tax27"]},"0")&"、付現 "&TEXT(C{RCR["tax27"]},"0")&"，付現少 "&TEXT(B{RCR["tax27"]}-C{RCR["tax27"]},"0")&"（2025 上半年付現 350）；本模型 FCFF 以帳面稅率 "&TEXT({I("tax")},"0.0%")&" 計 NOPAT 稅（FY2026 全年帳面所得稅 "&TEXT(PL!E{b_["taxx"]},"#,##0")&"），不模擬付現時差。"')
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
Rc.cell(r + 1, 1, "同業 P/S 取自 %s（現價日 %s；逾期 %d 家）；分母為各家毛額營收（含代墊），Dentsu 股數為第三方研究報告值；Publicis 自身 P/S 用 2025-12-31 股數 250.87M；歷史相對倍數：%s。" % (PPF, PP["as_of"], PPC["n_stale"], RM_TXT))
Rc.cell(r + 2, 1, "2026 上半年（截至 2026-06-30）已滾入：資產負債表日 2026-06-30（現金、金融負債、非控制權益、股數）；DCF 的 FY2026 只計全年 FCFF 減上半年已實現；第三季淨營收已滾入 FY2026 基期。2026-09-30 淨債務 1,598（Q3 新聞稿）未用作資產負債表日，因第三季無完整現金流量表。LiveRamp 於 2026-11 初完成收購，價款列在 FY2026 下半年 FCFF。")
Rc.cell(r + 3, 1, "earn-out 與少數股權買斷承諾：已含在公司毛債務 3,326 內（H1 簡報毛債務表列 Earn out / Buy out 550），估值不另扣。權益法投資 45 計入估值橋；其他非流動金融資產 304（押金、貸款、創投投資等混合），不計入（影響見 Val 頁對照列）。未找到：各業務別淨營收金額與利益率（只揭露占比）、Epsilon 與 Sapient 單獨營收、AI 相關營收金額（簡報數字標示不清）、員工計費工時、LiveRamp 收購價格分攤與完成日匯率、賣方 IFRS EPS 共識、β 第二來源；詳見 research_publicis.md。")
RC_END = r + 3
r = RC_END + 2
Rc.cell(r, 1, "6. 股票薪酬加回 DCF 讀數（G5 第 3 條；只作對照，不進加權目標價）").font = BOLD
RC_SBC = r + 1
Rc.cell(RC_SBC, 1, "DCF 目標價（標準：股票薪酬費用化；情境加權；EUR）"); Rc.cell(RC_SBC, 2, f"=Val!B{VR['dcf_tp']}")
Rc.cell(RC_SBC + 1, 1, "DCF 目標價（股票薪酬加回；情境加權；EUR）"); Rc.cell(RC_SBC + 1, 2, f"=Val!B{VR['sbc_dcf12']}")
Rc.cell(RC_SBC + 2, 1, "每股價值（評價日；情境 B；標準／股票薪酬加回；EUR）"); Rc.cell(RC_SBC + 2, 2, f"=Val!D{VR['vps0']}"); Rc.cell(RC_SBC + 2, 3, f"=Val!D{VR['sbc_vps']}")
Rc.cell(RC_SBC + 3, 1, "說明")
Rc.cell(RC_SBC + 3, 2, f'="股票薪酬加回使 DCF 目標價由 "&TEXT(B{RC_SBC},"0.00")&" 升至 "&TEXT(B{RC_SBC+1},"0.00")&" 歐元（"&TEXT(Val!B{VR["sbc_cmp"]},"+0.0%")&"）；若改用加回讀數，加權目標價為 "&TEXT(Val!B{VR["sbc_w"]},"0.00")&" 歐元（上檔 "&TEXT(Val!C{VR["sbc_w"]},"+0.0%;-0.0%")&"）。只作對照，不進加權目標價。"')
RC_END2 = RC_SBC + 3

# ---------------- Sens 頁
Se = SH["Sens"]
Se["A1"] = "敏感度：In 頁每個有「敏感度低／高」區間的輸入，一次動一個、整本 LibreOffice 重算；表中為加權目標價相對基準。情境專屬列與情境權重不列（三情境本身就是情境分析）。"
Se["A2"] = "token 價格高案（cps 高）只動成本一邊，標「上界」；另列價格與自動化量聯動、模型路由（改用便宜模型）的組合案（原則第 44 條），以及 rel_mult 的對照案（2021-12～2023-06 重估前中位、本公司現行 P/S 相對值、退路值 1.00），與同業 P/S 改用資料庫最近一季中位的案。群組 IF_HoldEcon 不適用。"
fp = hashlib.sha256(json.dumps([(k, str(wb["In"].cell(IR[k], 5).value)) for k in sorted(IR)], ensure_ascii=False).encode()).hexdigest()[:12]
BUILD_ID = f"{SLUG}-v{VER}-{fp}"
sens = json.load(open(SENS, encoding="utf-8")) if SENS and os.path.exists(SENS) else None
Se.cell(3, 1, "build_id"); Se.cell(3, 4, BUILD_ID)
Se.cell(4, 1, "模型狀態"); Se.cell(4, 4, "CURRENT" if (sens and sens.get("fingerprint") == fp) else "STALE")
Se.cell(5, 1, "基準加權目標價（本檔）"); Se.cell(5, 4, f"=Val!B{VR['tp']}")
Se.cell(6, 1, "敏感度重算時的基準加權目標價"); Se.cell(6, 4, sens["base_tp"] if sens else None)
Se.cell(7, 1, "敏感度重算時的輸入指紋"); Se.cell(7, 4, sens["fingerprint"] if sens else None)
hdr_r = 9
for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（歐元）", "投資建議"], 1): Se.cell(hdr_r, j, h).font = BOLD
SE_ROWS = []
if sens:
    rr = hdr_r + 1
    for case in sens["cases"]:
        Se.cell(rr, 1, case["label"]); Se.cell(rr, 2, case["setting"]); Se.cell(rr, 3, case["side"])
        Se.cell(rr, 4, case["tp"]); Se.cell(rr, 5, f"=D{rr}/$D$5-1"); Se.cell(rr, 6, case["key"]); Se.cell(rr, 7, case["dcf"]); Se.cell(rr, 8, f"=G{rr}-Val!$B${VR['dcf_tp']}"); Se.cell(rr, 9, case["rec"])
        SE_ROWS.append(rr); rr += 1
    Se.cell(rr + 1, 1, "註：tp_w（情境權重）與 scn_*（情境驅動）不列：三情境並列已涵蓋；he_*（Tokenomics 持有成本）不適用：Publicis 不持有算力。")
SE_END = hdr_r + len(SE_ROWS)

# ---------------- Sources 頁
So = SH["Sources"]
So["A1"] = "來源與版本"; So.cell(2, 1, "項目"); So.cell(2, 2, "內容")
src_rows = [("Tokenomics 快照", f"{TK['source']['version']}（{TK['source']['file']}；commit {TK['source']['commit'][:7]}）；名稱：IF_TaskLen、IF_TaskTokFresh／Cached／Dec、IF_PriceFresh／Cached／Out_Terra／Sol／Astra、IF_TaskSucc_Terra／Sol／Astra（data/tokenomics_snapshot_v22.6.json）"),
            ("研究包", RES),
            ("公司公告", "FY2025 業績新聞稿（2026-02-03）；2026 上半年業績新聞稿與法說簡報（2026-07）；2026 第三季營收新聞稿（2026-10-13，menafn 轉載）；LiveRamp 收購（2026-05-17 宣布、2026-11 初完成）"),
            ("LiveRamp", LRK + "；收購條件：" + LRD),
            ("同業", "Omnicom：SEC 10-Q 2026 Q3；WPP：SEC 6-K 與 20-F；Dentsu：決算短信與第三方報告；Havas：公司新聞稿（皆經 data/px/peer_fundamentals_%s.csv）" % PX.DATE),
            ("同業倍數", "同業 P/S：software_ai/data/relmult_hist/out/%s（價格日 %s）；同業 OMC、WPP_L、DENTSU、HAVAS（companies.d/publicis.json）" % (PPF, PP["as_of"])),
            ("歷史相對倍數", "software_ai/data/relmult_hist/out/publicis.json（產生日 %s；方法 %s；PS %d 點、PSG %d 點；半年報公司）" % (RM.get("generated", "—"), RM_METHOD, RM_VP.get("ps", 0), RM_VP.get("psg", 0))),
            ("市場資料", "software_ai/data/px/%s（PUB 收盤 %s；EURUSD %.4f）；software_ai/data/market_params_%s.json（法國 10 年期 rf %s）；Beta：StockAnalysis 統計頁（2026-11-08）；賣方共識：StockAnalysis 預測頁（2026-10-14）" % (PXF, PXS, FXC["rate"], PX.DATE, RFD.isoformat())),
            ("本版事前驗證", "未做")]
for i, (a, b2) in enumerate(src_rows, 3): So.cell(i, 1, a); So.cell(i, 2, b2)

# ---------------- README 頁
Rm = SH["README"]
VB = lambda k, col="B": f"Val!{col}{VR[k]}"
sb = SR["B"]
Rm["A1"] = (f'="Publicis Groupe 個股模型 v{VER}｜市場輸入截止 {PXS}、財報最新年度 FY2025、最新半年 2026 上半年（資產負債表日 "&TEXT({I("bs_date")},"yyyy-mm-dd")&"）、第三季淨營收已滾入｜成品日 {VDATE}｜股價基準日 "&TEXT({I("px_date")},"yyyy-mm-dd")&"｜Tokenomics {TK["source"]["version"]}｜build_id {BUILD_ID}｜本版未做事前驗證"')
Rm["A2"] = "命題、結論與重點觀察的數字由公式自本檔其他頁組字（不手寫）。"
Rm["A3"] = (f'="命題：Publicis 在廣告代理與行銷服務次產業中 AI 方向屬「分歧」：Connected Media（媒體、Epsilon 資料、商務；占淨營收 62%）與 2026-11 併入的 LiveRamp 讓它能從按人力計費轉向資料與平台收費；Intelligent Creativity（25%）與 Technology（Sapient，13%）按工時計費，AI 壓縮工時。情境 B 在 FY2032 的 AI 淨效果（淨營收口徑）為 "&TEXT(Seg!K{sb["net"]}/1000,"0.00")&" 十億歐元（新服務 "&TEXT(Seg!K{sb["incr"]}/1000,"0.00")&" − 定價侵蝕 "&TEXT(Seg!K{sb["eros"]}/1000,"0.00")&" − 自製流失 "&TEXT(Seg!K{sb["dis"]}/1000,"0.00")&" ＋ Connected Media 淨增量 "&TEXT(Seg!K{sb["m_incr"]}/1000,"0.00")&" − 推論成本 "&TEXT(Seg!K{sb["inf"]}/1000,"0.00")&"），FY2032 營業利潤率（淨營收口徑）"&TEXT(PL!K{OMR},"0.0%")&"（FY2026 "&TEXT(PL!E{OMR},"0.0%")&"）。"')
Rm["A4"] = "命題的可證偽指標：淨營收有機成長是否持續領先同業（2026 前九月 +4.8%，WPP −3.9%）、Connected Media 占比是否續升、人事成本占淨營收是否續降（2026 上半年 65.6%，去年 66.7%）而利潤率上升、Technology 是否止跌、LiveRamp 併入後成長是否維持；任何一項偏離情境區間即須重估。"
Rm["A5"] = (f'="投資建議（在自動化、價格保留、新服務、客戶自製流失與 Connected Media 淨效果五項落在情境 A 到 C 區間的基準假設下）："&{VB("rec")}&"；加權目標價 "&TEXT({VB("tp")},"0.00")&" 歐元，上檔空間 "&TEXT({VB("up")},"+0.0%;-0.0%")&"（現價 "&TEXT({VB("px")},"0.00")&" 歐元，"&TEXT({VB("px_date")},"yyyy-mm-dd")&"）"')
Rm["A6"] = (f'="一、DCF 目標價 "&TEXT({VB("dcf_tp")},"0.00")&"、Comparable 目標價 "&TEXT({VB("comp_tp")},"0.00")&" 歐元；情境 B 落差 "&TEXT({VB("gap")},"+0.00;-0.00")&" 歐元，其中時點 "&TEXT({VB("gap_t")},"+0.00;-0.00")&"、倍數 "&TEXT({VB("gap_m")},"+0.00;-0.00")&"、股票薪酬 0、槓桿 0。"')
Rm["A7"] = (f'="二、情境 B FY2026 淨營收 "&TEXT(PL!E{b["nr"]}/1000,"0.0")&" 十億歐元（核心 "&TEXT(PL!E{b["core"]}/1000,"0.0")&"、LiveRamp "&TEXT(PL!E{b["lrr"]}/1000,"0.00")&"），營業利潤率 "&TEXT(PL!E{OMR},"0.0%")&"（指引略高於 18.2%）；FY2027 含 LiveRamp 全年淨營收 "&TEXT(PL!F{b["nr"]}/1000,"0.0")&" 十億歐元。"')
Rm["A8"] = (f'="三、每任務推論成本（Tokenomics Sol 層級）"&TEXT(Seg!E{sb["cps"]},"0.00")&" 歐元，FY2032 推論成本僅占淨營收 "&TEXT(Seg!K{sb["inf"]}/Seg!K{sb["nr"]},"0.00%")&"；AI 對 Publicis 的影響在按工時計費業務的定價與流失、以及 Connected Media 的資料與平台份額，不在推論成本。"')
Rm["A9"] = (f'="四、現價隱含 FY2032 營業利益率（營收口徑）"&TEXT(RevDCF!B{RV["m_imp"]},"0.0%")&"（情境 B 為 "&TEXT(RevDCF!B{RV["m_fy32"]},"0.0%")&"）；現行 P/S "&TEXT({VB("own_ps")},"0.00")&" 倍，為同業中位數 "&TEXT({VB("ps_med")},"0.00")&" 倍的 "&TEXT({VB("own_ratio")},"0.00")&" 倍（歷史讀數 "&TEXT({I("cm_adj")},"0.00")&"）；現行 EV／FY2026E EBITA "&TEXT({VB("own_mult")},"0.0")&" 倍；永續價值占 EV 約 "&TEXT(Val!D{VR["tvsh"]},"0%")&"。"')
Rm["A10"] = (f'="五、情境 A／B／C 加權目標價 "&TEXT(Val!C{VR["wb"]},"0.00")&"／"&TEXT(Val!D{VR["wb"]},"0.00")&"／"&TEXT(Val!E{VR["wb"]},"0.00")&" 歐元；FY2032 AI 淨效果 A／B／C 為 "&TEXT(Seg!K{SR["A"]["net"]}/1000,"0.00")&"／"&TEXT(Seg!K{SR["B"]["net"]}/1000,"0.00")&"／"&TEXT(Seg!K{SR["C"]["net"]}/1000,"0.00")&" 十億歐元。"')
Rm["A12"] = "v1.3 展示層"
Rm["A13"] = (f'="Publicis："&{VB("rec")}&"，加權目標價 "&TEXT({VB("tp")},"0.00")&" 歐元（上檔 "&TEXT({VB("up")},"+0.0%;-0.0%")&"）；本版未做事前驗證。"')
Rm["A14"] = "本版要點"
Rm["A15"] = "公司以淨營收（營收扣代墊）管理；淨營收依三大業務（Connected Media、Intelligent Creativity、Technology，按第三季占比分配）＋LiveRamp 呈現，加代墊等於合併營收，核對差 0；地區別淨營收（北美占 61%）列 Q 頁。"
Rm["A16"] = "命題模組為原型 L＋D：創意與科技按工時計價（自動化、價格保留、新服務、客戶自製流失），Connected Media 套部分自動化（k_cm）與資料平台淨效果 u；LiveRamp 以自身成長與利益率計。三大業務的 AI 前成長率、自動化比例、價格保留率、新服務、流失與 u 皆為 Assumed，情境分化依據見 In 頁。"
Rm["A17"] = "LiveRamp：2026-05-17 宣布、2026-11 初完成，企業價值 21.67 億美元（每股 38.50 美元全現金），列入 FY2026 下半年併購現金；FY2026 併入兩個月。預測只計有機成長，FY2027 起併購支出基準為 0（價值中性）。Comparable 主腿為 P/S（同業中位 P/S × rel_mult × 目標時點 TTM 營收 ÷ 股數）；rel_mult：" + RM_TXT + "。"
Rm["A18"] = "未做事項：股票薪酬加回 DCF 只作對照（不進加權目標價；占營收 0.5%，G13 不適用）；事前驗證；匯率：美國占淨營收約 59%，本模型以 2026 年平均匯率口徑外推、不另做美元走勢；2026-12-18 EURUSD 1.073 低於指引口徑 1.161＝美元走強，對以歐元報告的淨營收是順風（粗估約 +4～5%：美國占 59% × 美元相對指引基準升值約 8%），若維持，以歐元計的營收與利潤會高於模型；未入模型，屬保守，不列為下檔風險；Tokenomics 自用 AI 讀法 2 與 Wattonomics 對照不適用：Publicis 不自建算力。"
Rm["A19"] = (f'="合理性關卡（工作單 G3 第 3 條）："&IF({VB("g3_flag")}=1,"觸發，須診斷：","未觸發；")&"DCF 目標價÷現價 "&TEXT({VB("g3_dcf")},"0.00")&"、EV 最小值 "&TEXT({VB("g3_ev")}/1000,"0.0")&" 十億歐元、FY2026 核心淨營收對指引推算區間中點差 "&TEXT({VB("g3_rev")},"0.0%")&"、營業利潤率相對差 "&TEXT({VB("g3_om")},"0.0%")&"、評等 "&{VB("valr")}&"；cm_adj 達 "&TEXT({VB("cm_be")},"0.00")&" 時評等升為買進；恆等式核對皆為 0。"')
Rm["A20"] = "市場資料日期"
Rm["A21"] = (f'="現價 "&TEXT({I("px_date")},"yyyy-mm-dd")&" 收盤；無風險利率 "&TEXT({I("rf_date")},"yyyy-mm-dd")&"（與現價日相差 "&TEXT({VB("stale_rf")},"0")&" 個交易日，"&{VB("stale_rf","C")}&"）；同業 P/S 價格日 {PP["as_of"]}（逾期 {PPC["n_stale"]} 家）；無風險利率取 {RFC["source"].split("（")[0]}。2026 上半年（2026-07 公布）與第三季淨營收（2026-10-13 公布）已滾入。"')
Rm["A22"] = "主要失效條件（可觀察）：淨營收有機成長跌回 3% 以下（2026 Q1／Q2／Q3 為 4.5%／4.8%／5.0%，公司口徑）、Connected Media 成長掉到中個位數以下、Intelligent Creativity 轉負、Technology 衰退擴大、人事成本占淨營收回升、LiveRamp 成長低於 3%、大客戶流失（公司稱近 12 個月無重大流失）。"
Rm["A23"] = "風險登錄"
Rm["A24"] = "風險"; Rm["B24"] = "是否建模"; Rm["C24"] = "理由"; Rm["D24"] = "觀察指標"
risks = [("AI 取代創意、製作與程式開發工時（定價侵蝕）", "是", "a32、r 三情境；k_cm", "人事成本占淨營收、員工數"), ("客戶自製或改用平台 AI 工具", "是", "d32 三情境", "Intelligent Creativity 成長、大客戶流失"),
         ("資料與平台份額（Epsilon、LiveRamp；平台分流）", "是", "g_cm、u32、c_u、lr_g、lr_om", "Connected Media 成長、LiveRamp 營收"), ("Technology（Sapient）轉型專案延後", "是", "g_te", "Technology 有機成長"),
         ("推論成本", "是", "Tokenomics 任務 5 成本，Sens 上界", "其他營業費用率")]
for i, rk in enumerate(risks, 25):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm.cell(31, 1, "工作表：README、In、Q、Seg、PL、DCF、Val、RevDCF、Recon、Sens、Sources")
Rm["A33"] = "頁"; Rm["B33"] = "輸入"; Rm["C33"] = "推導量"; Rm["D33"] = "因果方向"
mp = [("Seg", "h1_nr、q3_nr、q4_25_nr、g4q、sh_cm、sh_ic、sh_te、g_cm、g_ic、g_te、k_cm、hc26、hrs、hg、a27、a32_A/B/C、r_A/B/C、n27、n32_A/B/C、d27、d32_A/B/C、u27、u32_A/B/C、tlen、cps、fxu、px_dec、lr_rev、lr_g、lr_m26、pt_r", "三大業務淨營收、定價侵蝕、自製流失、新服務、Connected Media 淨增量、推論成本、AI 後人力、LiveRamp、代墊", "AI 前成長 → 自動化與流失 → 侵蝕；資料平台 → u"),
      ("PL", "h1_sal、h1_sal25、h1_nr25、h1_om25、h1_dep25、h1_oox、h1_dep、om_h2d、cs、c_u、oo_dr、am_h1、am_run、lr_am、lr_om、h1_imp、h1_fin、h1_assoc、h2_fin、oth_net、h1_tax、tax、nci_pct、capex_pct、lease_pct、wc_k、h1_wc、wc_h2r、h1_acq、acq_h2、lr_ev、acq_run", "營業利潤、營業利益、EBITA、FCFF、淨利、EPS", "淨營收 − 人事 − 其他費用 − 折舊 → 營業利潤 → NOPAT → FCFF"),
      ("Val", "rf、beta_raw、erp、kd_sp、g_tv、ronic_sp、w_dcf、cm_adj、股數與淨現金", "WACC、DCF、P/S Comparable、加權目標價、評等", "FCFF 折現＋同業 P/S × TTM 營收 → 加權"),
      ("Sens", "In 頁敏感度低／高", "加權目標價、DCF 目標價、投資建議", "一次改一個輸入、整本重算")]
for i, rk in enumerate(mp, 34):
    for j, v in enumerate(rk, 1): Rm.cell(i, j, v)
Rm["A39"] = "版本沿革：v0.2（2026-12-24）：終值另扣稅後租賃利息；Comparable 除以基本股數、不扣非控制權益；v0.1（2026-12-21）：首版；結構以 Omnicom（原型 L＋A）為樣板，改為淨營收口徑三大業務＋LiveRamp（原型 L＋D）；半年報處理參照 Teleperformance；資料為 CSV（data/inputs/in.csv）＋建置程式。"
for ws_ in wb.worksheets:
    ws_.column_dimensions["A"].width = 52
    for col in "BCDEFGHIJK": ws_.column_dimensions[col].width = 14
wb["In"].column_dimensions["B"].width = 60; wb["In"].column_dimensions["H"].width = 70
wb.defined_names["PL_hdr"] = DefinedName("PL_hdr", attr_text="PL!$C$5:$K$5")
wb.defined_names["px"] = DefinedName("px", attr_text=f"In!$E${IR['px']}")
wb.defined_names["px_date"] = DefinedName("px_date", attr_text=f"In!$E${IR['px_date']}")
wb.save(OUT)
rowmap = {"IR": IR, "SR": SR, "PR": PR, "STR": STR, "SPR": SPR, "VR": VR, "DR": DR, "RV": RV, "RCR": RCR, "CK": CK, "QR": QR, "Q9R": Q9R, "SE_ROWS": SE_ROWS, "SE_END": SE_END, "SCN_H": SCN_H, "SCN_ROWS": SCN_ROWS,
          "BUILD_ID": BUILD_ID, "FP": fp, "HDR_R": hdr_r, "GATE": GATE, "TVC": TVC, "TV_END": TV_END, "RC_REV": RC_REV, "RC_END": RC_END, "RC_SBC": RC_SBC, "RC_END2": RC_END2, "CPS": CPS,
          "OWN_REL": OWN_REL, "RM_OK": RM_OK, "RM_PRE_MED": RM_PRE_MED, "OMR": OMR, "CHKQ": CHKQ}
if ROWMAP: json.dump(rowmap, open(ROWMAP, "w"), ensure_ascii=False, indent=1)
print("built", OUT, BUILD_ID)
