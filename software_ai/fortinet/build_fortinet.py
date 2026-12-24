#!/usr/bin/env python3
"""Fortinet（FTNT）個股模型 v0.3：命題（原型 P 按防護範圍計價）＋營收線 → 損益表 → FCFF DCF／同業 P/S。
用法：python3 software_ai/fortinet/build_fortinet.py [--no-sens]
  1. 建基準檔並以 LibreOffice 重算；2. 逐案整本重算（Sens）；3. 寫成品 dist/<日期>_Fortinet個股模型_v0.3.xlsx 並重算。
需要：python3＋openpyxl、LibreOffice（soffice）。暫存檔在 /home/claude/scratch/fortinet/wd（環境變數 WD 可覆寫）。
會計年度＝曆年（12 月 31 日止）；FY2025 為最近一個完整年度，FY2026 為 9 個月實績加第四季預測；評價日 2026-09-30（最近一期法定資產負債表）。"""
import copy, datetime, glob, hashlib, json, os, re, shutil, subprocess, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
SCR = os.environ.get("WD", "/tmp/g14/fortinet/wd")
VER, VDATE = "0.3", "20261224"
# 市場輸入（現價、rf、同業 P/S）一律讀共用資料檔（工作單 G14 第 1 節）；不寫死
import csv, importlib.util
_px_spec = importlib.util.spec_from_file_location("swai_px", os.path.join(ROOT, "software_ai", "data", "tools", "px.py"))
PX = importlib.util.module_from_spec(_px_spec); _px_spec.loader.exec_module(PX)
# 影響拆解用（工作單 G14 第 3 節）：FTNT_STEP=legacy_mid（前一版市場輸入＋終值期中，應重現 v0.1）／legacy_end（前一版市場輸入＋終值年底）；只算基準檔，不寫 dist
STEP = os.environ.get("FTNT_STEP") or ""
if STEP:
    PXD, PXCL, RFV, RFD = "2026-11-27", 139.48, 0.0485, "2026-11-25"
    PSFILE = "peer_ps_20261127_fortinet.json"
    PSDATES = {"PANW": "2026-11-24", "CHKP": "2026-11-27", "ZS": "2026-11-27", "CRWD": "2026-11-27"}
else:
    _pc = PX.close("FTNT"); _rf = PX.rf("US")
    PXD, PXCL, RFV, RFD = _pc["date"], _pc["close"], _rf["value"], _rf["date"]
    PSFILE = "peer_ps_%s_fortinet.json" % PX.DATE
    _pr = {r["代號"]: r for r in csv.DictReader(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "peer_ps.d", PX.DATE, "fortinet.csv"), encoding="utf-8-sig"))}
    PSDATES = {k: _pr[k]["價格日"] for k in ("PANW", "CHKP", "CRWD")}
    # Zscaler 已宣布由 CrowdStrike 換股收購，2026-12-24 起不進同業中位（規格第 5 節第 6 條）；只為並列三種處理而讀 Zscaler 模型的同一份同業檔
    _pr["ZS"] = {r["代號"]: r for r in csv.DictReader(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "peer_ps.d", PX.DATE, "zscaler.csv"), encoding="utf-8-sig"))}["ZS"]
    PSDATES["ZS"] = _pr["ZS"]["價格日"]
    PSROW = _pr
def _d(x): return datetime.datetime.strptime(x, "%Y-%m-%d")
RELJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", "fortinet.json"), encoding="utf-8"))
RELG = RELJ["groups"]["all"] if "groups" in RELJ else RELJ
PSJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", PSFILE), encoding="utf-8"))
PSG = PSJ["companies"]["fortinet"]["groups"]["all"]
# v0.3：基準同業 3 家（剔除已宣布被併購的 Zscaler）。並列 Zscaler 的另兩種處理（保留現價、改用公告前股價）、加入 NET／OKTA／S 的 6 家，與 3 家逐一拿掉一家。
# 每一種組合都用同一支共用程式、同一批歷史資料重算自己的歷史相對倍數（只換同業中位數而不重算係數，分子分母會是兩組不同的公司）。只讀共用庫，不寫檔。
# 歷史序列止於 2026-09-30，早於併購公告（2026-11-23），所以「保留現價」與「公告前股價」用同一個係數。
PEER3 = ["PANW", "CHKP", "CRWD"]; PEER4 = PEER3 + ["ZS"]; PEER6 = PEER3 + ["NET", "OKTA", "S"]
ZS_UN = 194.34   # Zscaler 公告前最後一日（2026-11-20）收盤的反推值：併購隱含價 260.41 ÷ 1.34（In 頁 zs_un）
def _alt_peers():
    import statistics
    sp = importlib.util.spec_from_file_location("swai_rmh", os.path.join(ROOT, "software_ai", "data", "tools", "relmult_hist.py"))
    rm = importlib.util.module_from_spec(sp); sp.loader.exec_module(rm); rm.write_csv = lambda R: None
    ps = dict(PSG["peers"])
    z = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", PSFILE.replace("fortinet", "zscaler")), encoding="utf-8"))["companies"]["zscaler"]
    ps["ZS"] = z["own_ps"]
    for k in PEER6: ps.setdefault(k, z["groups"]["all"]["peers"].get(k))
    pre = dict(ps, ZS=ZS_UN * float(PSROW["ZS"]["股數（百萬）"]) / float(PSROW["ZS"]["最新 TTM 營收（百萬）"]))
    sets = [("keep", "保留 Zscaler（最新收盤，含收購溢價）", PEER4, ps), ("pre", "保留 Zscaler 但用公告前股價 194.34 美元", PEER4, pre),
            ("p6", "另加 NET、OKTA、S（共 6 家）", PEER6, ps)] + [("x" + k, "再拿掉 " + k + "（剩 2 家）", [q for q in PEER3 if q != k], ps) for k in PEER3]
    res, _ = rm.analyse("fortinet_alt", "FTNT", {"all": PEER3, **{s[0]: s[2] for s in sets}})[:2]
    chk = res["groups"]["all"]["geo_base"]
    if abs(chk - RELG["geo_base"]) > 1e-9: raise SystemExit(f"共用庫重算的 3 家係數 {chk} 與 out/fortinet.json {RELG['geo_base']} 不同")
    out = []
    for k, lab, q, px_ in sets:
        g = res["groups"][k]; st = g["ps_stats"]
        out.append(dict(key=k, label=lab, peers=q, ps_med=statistics.median([px_[x] for x in q]), geo=g["geo_base"], rel=min(max(g["geo_base"], st["min"]), st["max"]), lo=st["min"], hi=st["max"]))
    return out, ps
ALT, ALTPS = _alt_peers()
OUTNAME = f"{VDATE}_Fortinet個股模型_v{VER}.xlsx"
TKJ = os.path.join(HERE, "data", "tokenomics_snapshot_v22.0.json")
TK = json.load(open(TKJ, encoding="utf-8"))
D = datetime.datetime
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); GREY = Font(color="666666")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
YEARS = list(range(2024, 2033)); COLS = {y: CL(3 + i) for i, y in enumerate(YEARS)}   # C..K（FY2024、FY2025 實績；FY2026E–FY2032E 預測）
HC = {2021: "D", 2022: "E", 2023: "F", 2024: "G", 2025: "H"}                        # Hist 欄
LASTA = 2025                                                                          # 最後一個完整實績年度
SRC = {  # 出處縮寫
    "K25": "Fortinet 10-K FY2025（2026-02-25 提交）https://www.sec.gov/Archives/edgar/data/1262039/000126203926000007/ftnt-20251231.htm",
    "K23": "Fortinet 10-K FY2023 https://www.sec.gov/Archives/edgar/data/1262039/000126203924000014/ftnt-20231231.htm",
    "R25Q4": "Fortinet 8-K 附件 99.1 FY2025 Q4 新聞稿（2026-02-05）https://investor.fortinet.com/node/27446/html",
    "R23Q4": "Fortinet 8-K 附件 99.1 FY2023 Q4 新聞稿 https://www.sec.gov/Archives/edgar/data/1262039/000126203924000006/ftntq4-2023ex991.htm",
    "R26Q1": "Fortinet 2026 Q1 新聞稿（2026-05-06）https://fortinet.gcs-web.com/static-files/98008e24-af31-46aa-a962-375e653af2a3",
    "R26Q2": "Fortinet 2026 Q2 新聞稿（2026-07-29）https://fortinet.gcs-web.com/static-files/e4ffcc79-194e-4ca3-9a69-8a51bd0a6314",
    "R26Q3": "Fortinet 8-K 附件 99.1 2026 Q3 新聞稿（2026-10-28）轉載 https://www.generation-nt.com/communiques-presse/fortinet-reports-strong-third-quarter-2026-financial-results-2083611 與 https://finviz.com/news/410526/fortinet-reports-strong-third-quarter-2026-financial-results（8-K 2026-10-28，SEC 檔案號 0001262039-26-000024）",
    "Q26Q3": "Fortinet 10-Q（季度截至 2026-09-30）https://www.sec.gov/Archives/edgar/data/1262039/000126203926000027/ftnt-20260930.htm",
    "Q25Q3": "Fortinet 10-Q（季度截至 2025-09-30）https://fortinet.gcs-web.com/static-files/554facb5-10b4-4c4c-a539-730e2a03e500",
    "PX1": ("software_ai/data/px/closes_" + PX.DATE + ".csv（代號 FTNT；Yahoo Finance 日線收盤，未還原股利、交易所當地日期）" if not STEP else "前一版（v0.1）現價 financialcontent.com FTNT 歷史價格頁 2026-11-27 收盤 139.48（影響拆解用）"),
    "PX2": "（共用資料檔單一來源；前一版另以 StockAnalysis.com 歷史價格頁核對 2026-11-20、11-25 兩日）",
    "SAS": "StockAnalysis.com FTNT 統計頁 https://stockanalysis.com/stocks/ftnt/statistics/（2026-11-13 收盤；頁面 2026-11-15 更新）",
    "SA": "StockAnalysis.com FTNT 預測頁（S&P Global）https://stockanalysis.com/stocks/ftnt/forecast/（頁面以 2026-11-25 收盤為基準；預測資料更新日 2026-11-04）",
    "YF": "Yahoo Finance https://finance.yahoo.com/quote/FTNT/key-statistics/（頁面未標日期；Beta 5Y Monthly 1.04）",
    "UE": "software_ai/unit_economics/build_unit_economics.py 的 P 原型輸入（Assumed 區間；變數名稱一致）",
    "MP": ("software_ai/data/market_params_" + PX.DATE + ".json（rf.US；^TNX 收盤，FRED DGS10 第二來源）" if not STEP else "前一版 software_ai/data/batch2_market_params.json（US 4.85%，2026-11-25）"),
    "PS": "software_ai/data/relmult_hist/out/" + PSFILE + "（讀 peer_ps.d/" + PSFILE[8:16] + "/fortinet.csv；Derived）",
}
INC_CO = "公司自訂指標或指引，有對資本市場溝通的動機"
INC_SELL = "賣方預估或目標價，與公司有承銷、研究業務往來"
INC_DATA = "資料商共識取自賣方預估"

# ====================================================================== 輸入清單
# (key, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因, 格式)
IN = []
def sec(t): IN.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", inc="", fmt="0.00"):
    IN.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, inc, fmt), __file__, has_src2=False))
PCT, PCT1, N0, N2 = "0.0%", "0.00%", "#,##0", "#,##0.00"

sec("A. 日期、現價、股數與資產負債（評價日＝2026-09-30，最近一期法定資產負債表；第四季單獨一欄）")
inp("data_date", "資料截止日（本版最晚一筆輸入）", "日期", None, _d(PXD), None, "Derived", "共用資料檔價格日（closes_" + PX.DATE + ".csv）；研究包 data/facts_fortinet.csv 擷取日 2026-11-27 為最晚的人工擷取", "README 首列分列資料截止日、成品日、股價基準日（原則第 10 節第 41 條）", "", "yyyy-mm-dd")
inp("px_date", "股價基準日（現價日；共用資料檔收盤日）", "日期", None, _d(PXD), None, "Verified", SRC["PX1"], "目標時點＝本值加 12 個月（第 26 條）；讀共用資料檔，不寫死（工作單 G14 第 1 節）", "", "yyyy-mm-dd")
inp("val_date", "評價日（最近一期法定資產負債表日）", "日期", None, D(2026, 9, 30), None, "Verified", SRC["Q26Q3"] + "；資產負債表", "FY2026 第四季（2026-10-01 至 12-31）在 PL 頁以單獨一欄（stub）計入，比例＝第四季營收占 FY2026E 營收", "", "yyyy-mm-dd")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "公式", "折現期間自評價日起、持有期間自現價日起，Val 頁並列", "", "yyyy-mm-dd")
inp("px", "現價（" + PXD + " 收盤；共用資料檔）", "US$", None, PXCL, None, "Verified", SRC["PX1"], "Yahoo Finance 日線收盤（未還原股利），非交易所官方收盤價；前一版現價 139.48（2026-11-27，financialcontent.com）", "", N2)
inp("sh_out", "流通股數（2026-10-27，10-Q 封面）", "百萬股", None, 734.709741, None, "Verified", SRC["Q26Q3"] + "；封面 734,709,741 股", "封面日期晚於評價日 2026-09-30（處理方式同 Palo Alto 模型）；資產負債表 2026-09-30 已發行 734.6", "", "#,##0.00")
inp("rsu", "未歸屬 RSU（全額計入 DCF 股數）", "百萬股", None, 7.7, None, "Verified", SRC["Q26Q3"] + "；股權獎酬附註（2026-09-30 未歸屬 7.7）", "DCF 標準規格第 3 節：RSU 全額；沒收率未揭露", "", N2)
inp("opt_n", "流通員工選擇權（2026-09-30）", "百萬股", None, 5.5, None, "Verified", SRC["Q26Q3"] + "；股權獎酬附註", "以庫藏股法計入（現價高於履約價）", "", N2)
inp("opt_k", "選擇權加權平均履約價", "US$", None, 59.15, None, "Verified", SRC["Q26Q3"] + "；股權獎酬附註", "已可行使 4.0 百萬股、履約價 48.60；以全部流通者的加權值計", "", N2)
inp("psu", "未歸屬 PSU（績效型，達標機率無證據）", "百萬股", None, 0.2, None, "Analogy", SRC["Q25Q3"] + "（2025-09-30 為 0.2）", "2026-09-30 流通 PSU 數未找到（10-Q 只載 9 個月授予約 0.1、歸屬約 0.1）；以上年同日數類比，量級小於股數的 0.03%", "", N2)
inp("psu_in", "PSU 計入比例", "比例", 0, 0, 1, "Assumed", "DCF 標準規格第 3 節（績效型獎酬只作敏感度）", "基準 0，高案全數計入", "", "0.00")
inp("cash_0", "現金、短期與長期投資（2026-09-30）", "US$M", None, "=h_n26_cash+h_n26_sti+h_n26_lti", None, "Derived", SRC["Q26Q3"] + "；資產負債表 3,750.6＋1,048.4＋519.4", "", "", N0)
inp("debt", "債務本金（2031 年到期 2.2% 優先無擔保票據；2026 年票據已於 2026-03-15 償還）", "US$M", None, 500.0, None, "Verified", SRC["Q26Q3"] + "；債務附註（本金 500.0、帳面 497.1、公允價值約 432.0）", "只計債務本金；營業租賃不計（規格 G2 第 5 條）；無融資租賃揭露", "", N0)
inp("sh_q", "稀釋股數起點（2026 年第三季 GAAP 稀釋加權股數）", "百萬股", None, 742.6, None, "Verified", SRC["R26Q3"] + "；損益表（Q3 742.6；Q1 742.8、Q2 739.9）", "預測股數的滾動起點：用最近一季而非 FY2025 第四季 748.0，因 FY2026 前三季已實現的稀釋加權平均為 741.7", "", "#,##0.0")

sec("B. 折現率與終值")
inp("rf", "無風險利率（10 年美債）", "%", None, RFV, None, "Verified", SRC["MP"] + "；US " + ("%.2f%%" % (RFV * 100)) + "（" + RFD + "）", "讀共用資料檔，不寫死（工作單 G14 第 1 節）；前一版 4.85%（2026-11-25）", "", PCT1)
inp("rf_date", "無風險利率基準日", "日期", None, _d(RFD), None, "Verified", SRC["MP"], "供逾期天數公式使用", "", "yyyy-mm-dd")
inp("beta", "β（Blume 調整後；兩來源原始值皆 1.04）", "x", "=0.67*1.04+0.33-0.15", "=MEDIAN(0.67*1.04+0.33,0.67*1.04+0.33)", "=0.67*1.04+0.33+0.15", "Derived", SRC["SAS"] + "（5Y 1.04）；" + SRC["YF"], "兩來源皆 1.04，故基準＝1.027；低／高為 ±0.15（Assumed 區間，非來源差異）。兩個來源都是資料商且 Yahoo 頁面未標日期", "", "0.000")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節（預設 5%，區間 4–6%）", "", "", PCT)
inp("kd", "稅前債務成本＝rf＋利差", "%", None, "=rf+0.007", None, "Derived", "同 Meta v0.2.1 In 頁 kd（rf＋0.70%）", "債務占資本約 0.5%，影響極小；2031 年票據票面 2.2%、公允價值 432.0 對本金 500.0，市場殖利率高於票面", "", PCT1)
inp("g", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格第 3 節（預設 3%，區間 2–4%）", "", "", PCT)
inp("wacc_adj", "WACC 加減（Sens 用）", "%", -0.01, 0, 0.01, "Assumed", "DCF 標準規格第 4 節：WACC ±1pt", "基準 0", "", PCT)
inp("ronic_x", "RONIC 高於 WACC 的幅度", "%", None, 0, 0.05, "Assumed", "DCF 標準規格第 3 節：RONIC 預設＝WACC", "基準 0（新投資價值中性）", "", PCT)
inp("tv_alt", "終值改用 FCFF×(1＋g) 的替代法（0＝NOPAT 法）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節", "", "", "0")
inp("tv_end", "終值折現時點（1＝最後預測年度 FY2032 年底，工作單 G14 第 2 節第 3 點的全批統一慣例；0＝FY2032 期中，前一版慣例）", "開關", (0 if STEP != "legacy_mid" else None), (1 if STEP != "legacy_mid" else 0), (None if STEP != "legacy_mid" else 1), "Assumed", "tools/fcff_dcf.py 慣例：永續價值視為最後一個預測年度年底的價值，折現年數＝評價日到該年度年底；DCF 標準規格第 26 行只規定年度現金流期中折現", "v0.1 取期中（終值折現年數 5.7575，比年底 6.2575 少 0.5 年）；本版改年底。低案 0＝前一版慣例，Sens 單列一案「終值以最後一年期中折現（前一版慣例）」供對照；只動永續價值的折現年數", "", "0")

sec("C. 命題模組（原型 P 按防護範圍計價；變數名稱與 software_ai/unit_economics 一致，v0.2 改讀 unit_economics）")
inp("P_mod", "每受保護單位模組數", "個", 2, 4, 7, "Assumed", SRC["UE"], "Fortinet 不揭露受保護單位數與模組採用分布；只作比例尺（單位數由 Service 營收反推）", "", "0.0")
inp("P_px", "每模組每受保護單位年價", "US$/年", 8, 20, 40, "Assumed", SRC["UE"], "同上，只影響單位數與推論成本占比的尺度，不影響營收", "", N2)
inp("P_rho", "代理身分單價 ÷ AI 前單位單價", "x", 0.02, 0.10, 0.30, "Assumed", SRC["UE"], "代理身分（與 AI 基礎設施流量）以批量或用量計價，單價遠低於人類端點", "", "0.00")
inp("P_n26", "受保護代理身分數（每 1 個 AI 前單位）FY2026", "個", 0.02, 0.05, 0.15, "Assumed", SRC["UE"], "只計被納入計價者；FY2025 視同 FY2026 起點（AI 增量相對 FY2026 計）", "", "0.00")
inp("P_m26", "模組加購（占 AI 前單位營收）FY2026", "%", 0.0, 0.02, 0.05, "Assumed", SRC["UE"], "", "", PCT)
inp("P_e26", "AI 原生競爭造成的價格侵蝕 FY2026", "%", 0.0, 0.01, 0.03, "Assumed", SRC["UE"], "", "", PCT)
inp("P_k26", "AI 資安分析次數（每單位每年）FY2026", "次/年", 1, 4, 10, "Assumed", SRC["UE"], "任務固定為 Tokenomics 任務 3「單代理（工具迴圈）」", "", N0)
inp("P_tier", "分析使用的模型層級（1 Luna／2 Terra／3 Sol／4 Astra）", "序號", 1, 2, 3, "Assumed", SRC["UE"], "大量告警用中低層級；選哪一層屬 Analogy", "", "0")
inp("g_px", "模型 API 市場單價年變化｜待 AI供應鏈 登錄", "%/年", -0.50, -0.25, 0.0, "Assumed", SRC["UE"], "Tokenomics 契約無未來單價路徑名稱，依工作單以區間作敏感度", "", PCT)
inp("g_tok", "每任務 token 數年變化", "%/年", 0.0, 0.20, 0.50, "Assumed", SRC["UE"], "代理迴圈加長、思考加深", "", PCT)
inp("ovh", "實際工作負載 token ÷ Tokenomics 參考工作負載", "x", 1.0, 3.0, 8.0, "Analogy", SRC["UE"], "重試、驗證、長上下文；類比證據見 unit_economics README；Fortinet 未揭露 token 量或代理任務量，故無揭露可校準（G2 第 1 條）", "", "0.0")
inp("P_n32_A", "情境 A：受保護代理身分數 FY2032", "個", None, 1.5, None, "Assumed", SRC["UE"] + "（P_n32 區間 0.20–3.00）", "樂觀：代理部署與 AI 資料中心流量檢查成為必選安全層，Fortinet 的 FortiGate／FortiAIGate 被計價", "", "0.00")
inp("P_n32_B", "情境 B：受保護代理身分數 FY2032", "個", None, 0.8, None, "Assumed", SRC["UE"] + "（P_n32 基準）", "", "", "0.00")
inp("P_n32_C", "情境 C：受保護代理身分數 FY2032", "個", None, 0.2, None, "Assumed", SRC["UE"] + "（P_n32 下緣）", "保守：代理身分多由雲端與模型商內建、不另計價", "", "0.00")
inp("P_m32_A", "情境 A：模組加購 FY2032", "%", None, 0.18, None, "Assumed", SRC["UE"] + "（P_m32 區間 3–25%）", "樂觀：Unified SASE、SecOps 等加購帶動平台化（公司揭露 Unified SASE 帳單成長，無 ARR；Interested-party）", "", PCT)
inp("P_m32_B", "情境 B：模組加購 FY2032", "%", None, 0.10, None, "Assumed", SRC["UE"] + "（P_m32 基準）", "", "", PCT)
inp("P_m32_C", "情境 C：模組加購 FY2032", "%", None, 0.03, None, "Assumed", SRC["UE"] + "（P_m32 下緣）", "", "", PCT)
inp("P_e32_A", "情境 A：價格侵蝕 FY2032", "%", None, 0.02, None, "Assumed", SRC["UE"] + "（P_e32 區間 0–15%）", "樂觀：AI 原生新進者與網路設備商內建安全功能未取得價格影響力", "", PCT)
inp("P_e32_B", "情境 B：價格侵蝕 FY2032", "%", None, 0.05, None, "Assumed", SRC["UE"] + "（P_e32 基準）", "", "", PCT)
inp("P_e32_C", "情境 C：價格侵蝕 FY2032", "%", None, 0.12, None, "Assumed", SRC["UE"] + "（P_e32 上緣附近）", "保守：Cisco 等網路廠商與雲端平台把安全功能內建（10-Q 風險因素列為競爭壓力）、拉低單價", "", PCT)
inp("P_k32_A", "情境 A：AI 資安分析次數 FY2032", "次/年", None, 100, None, "Assumed", SRC["UE"] + "（P_k32 區間 10–150）", "樂觀情境代理活動多，分析次數與推論成本同步較高", "", N0)
inp("P_k32_B", "情境 B：AI 資安分析次數 FY2032", "次/年", None, 40, None, "Assumed", SRC["UE"] + "（P_k32 基準）", "", "", N0)
inp("P_k32_C", "情境 C：AI 資安分析次數 FY2032", "次/年", None, 15, None, "Assumed", SRC["UE"] + "（P_k32 下緣）", "", "", N0)

sec("D. 營收線驅動（Product 硬體與授權；Service 的 Security subscription 與 Technical support and other 由受保護單位驅動）")
inp("gq_4", "Product 2026 年第四季年增（對 2025 年第四季 691.1）", "%", 0.12, 0.25, 0.40, "Assumed", "Q1–Q3 實績年增 40.5%／51.9%／36.8%（Derived，新聞稿）；公司 Q4 與全年指引隱含約 +20%（Interested-party，只作參照）；2025 年 Q3→Q4 季增 23.6%、2024 年 21%", "FY2026 Product＝前三季實績 2,183.1＋第四季預測；區間下緣取指引隱含值以下、上緣取前三季趨勢", "", PCT)
inp("gu_26", "受保護單位數年增 FY2026（Service）", "%", 0.11, 0.125, 0.14, "Assumed", "FY2026 前九個月 Service 營收年增 12.6%（Derived，10-Q）；Q3 單季 12.7%；RPO 未來 12 個月部分 2026-09-30 對上年同日 +14.0%（3.98／3.49，Derived，10-Q）", "與 Service 營收成長同義（每單位營收 FY2026 起點不變）；不以公司指引校準", "", PCT)
inp("gu_32", "受保護單位數年增 FY2032（Service）", "%", 0.04, 0.07, 0.10, "Assumed", "類比：Service 年增 2022 +26%、2023 +28%、2024 +20%、2025 +13%（Derived）；遞延收入 2026-09-30 年增 19.3%（Derived）", "FY2026 起線性收斂到 FY2032；無機制可證明減速終點", "", PCT)
inp("gp_27", "Product 營收年增 FY2027", "%", -0.10, 0.08, 0.18, "Analogy", "類比：2022 年 +42.0% 之後第一年（2023 年）+8.2%、第二年 −1.0%（10-K FY2023、FY2025；1,780.5→1,927.3→1,908.7，Derived）；FY2026E 是激增年，FY2027 對應的是第一年。公司不給 FY2027 指引", "v0.3：+5% → +8%。前版取兩年平均附近（約 +3.5%）再上調，對應年份不對；低案 −10% 為 FY2026 墊高基數回吐（Assumed 下緣），高案 +18% 為 2025 年 +16% 再略高。FY2027 起線性收斂到 FY2032", "", PCT)
inp("gp_32", "Product 營收年增 FY2032", "%", 0.01, 0.04, 0.07, "Analogy", "類比：2023–2025 年複合 +7.4%（Derived）；無直接證據", "", "", PCT)
inp("tail_dist", "經銷商流失（FY2028 一次性損失受保護單位與 Product 比例）", "%", 0.0, 0.0, 0.10, "Assumed", SRC["Q26Q3"] + "；2026 前九個月 Distributor A／B／C 占營收 27%／15%／12%（合計 54%）；六家經銷商占應收 63%", "事件型尾端風險（第 19 條）：基準 0，高案一次性損失 10%（Service 單位與 Product 同比）", "", PCT)

sec("E. 利潤、現金流與股數（基準＝最近四季實績為起點；費用率依歷史規模經濟延伸，低案全期持平；第 35 條與 G3 第 1 條）")
inp("nm_0", "Non-GAAP 營業利益率（最近四季，核心率；扣 AI 增量前）", "%", 0.33, "=h_ttm_ngebit/h_ttm_rev", 0.40, "Interested-party", SRC["R26Q3"] + "；SBC、併購攤銷等調節（TTM：Q4 2025＋前三季 2026）", "公司自訂 non-GAAP；FY2026 指引 36.5–37.5%、Q4 指引 35.5–37.5% 只在 Recon 對照。低案含記憶體成本壓縮硬體毛利（Product 毛利率 Q3 64.4% 對上年 67.7%）", INC_CO, PCT)
inp("nm_up", "Non-GAAP 營業利益率每年改善", "pt/年", 0, 0.004, 0.010, "Derived", "FY2024 35.0% → FY2025 35.5%（+0.5pt）；最近四季 37.4%（+1.9pt，含漲價與營業費用成長 12% 對營收成長 22%）；基準取最近一個完整年度斜率 0.4pt，高案取最近四季斜率的一半", "G3 第 1 條：成長型公司費用率不凍結；低案＝全期持平（下緣）。營收成長減速後營業費用槓桿減弱，故基準不取 2026 的斜率", INC_CO, PCT)
inp("sbc_pct", "股票薪酬（SBC，non-GAAP 調節項）占營收", "%", 0.03, "=h_ttm_sbc/h_ttm_rev", 0.05, "Derived", SRC["R26Q3"] + "；調節表（TTM＝FY2025 282.1 − 9M2025 209.0 ＋ 9M2026 236.0）", "DCF 以 NOPAT 扣股票薪酬、不加回", "", PCT)
inp("sbc_dn", "SBC 占營收每年下降", "pt/年", 0, 0.003, 0.006, "Derived", "SBC ÷ 營收：FY2022 5.0%、FY2023 4.7%、FY2024 4.4%、FY2025 4.1%、最近四季 3.9%；FY2022 至 FY2025 斜率約 −0.3pt／年（Derived）", "G3 第 1 條：規模經濟有歷史證據，基準延伸；低案＝全期持平（下緣）；高案＝FY2021–FY2025 平均斜率 −0.5pt 的上取整", "", PCT)
inp("amort_run", "收購無形資產年攤銷（年化最近一季）", "US$M", 20, "=4*h_q326_amort", 60, "Derived", SRC["R26Q3"] + "；調節表 Q3 2026 8.9×4", "受剩餘餘額限制（MIN）；其他無形資產淨額 2026-09-30 為 74.4；終值年排除", "", N0)
inp("ysd", "現金與投資收益率（利息收入淨額占平均餘額）", "%", 0.02, "=(h_ttm_ii-h_ttm_ie)/AVERAGE(h_cashinv_25,cash_0)", 0.04, "Derived", SRC["Q26Q3"] + "；TTM 利息收入 141.1 減利息支出 14.8，除以 2025 年底與 2026-09-30 平均現金與投資", "其他收入（含權益法損益）不預測", "", PCT)
inp("tax", "有效稅率（GAAP 與 non-GAAP 預測用）", "%", 0.15, 0.18, 0.21, "Derived", SRC["R26Q3"] + "；non-GAAP 稅率固定 18%（公司設定）；GAAP 有效稅率 FY2025 19.2%、2026 前九個月 16.7%", "", "", PCT)
inp("tax_dcf", "DCF 現金稅率（NOPAT 用）", "%", 0.14, 0.17, 0.21, "Assumed", SRC["Q26Q3"] + "；2026 前九個月已付所得稅 318.5（占稅前利益 14.9%）、2025 同期 333.9（20.5%）；FDDEI 扣除 2026 前九個月 104.1", "第 40 條：現金稅率與模型稅率差距大於 3 個百分點故列 Sens", "", PCT)
inp("dep_pct", "折舊（不含收購無形資產攤銷）占營收", "%", 0.012, "=(h_da_25-h_amort_25)/h_rev_25", 0.022, "Derived", SRC["R25Q4"] + "；現金流量表折舊與攤銷 152.0 減攤銷 50.7", "", "", PCT)
inp("cx_pct", "資本支出占營收（含房地產購置）", "%", 0.025, "=AVERAGE(h_cx_23/h_rev_23,h_cx_24/h_rev_24,h_cx_25/h_rev_25,h_ttm_cx/h_ttm_rev)", 0.06, "Derived", SRC["R25Q4"] + "；FY2023–FY2025 與最近四季資本支出 ÷ 營收的平均（3.8%、6.4%、5.4%、3.2%）", "不扣除公司「房地產相關」加回項（FY2025 289.7），該支出是實際現金流出；公司 2026 資本支出指引 390–420（Interested-party，只作參照）", "", PCT)
inp("nwc_r", "營運資金淨流入 ÷ 營收增量（含遞延收入）", "比率", 0.20, 0.35, 0.50, "Assumed", "對照：營業現金流減淨利、SBC、折舊攤銷所得殘差 ÷ 營收增量，FY2021 0.80、FY2022 0.51、FY2023 0.48、FY2024 0.20、FY2025 0.36、最近四季 0.71（Derived，含遞延稅項與遞延合約成本雜訊）", "基準取 FY2024–FY2025 區間中段、低於五年平均；成長減速時遞延收入流入縮小", "", "0.00")
inp("bb", "年度買回（占用現金，不計入 DCF）", "US$M", 0, 1200, 2500, "Assumed", SRC["Q26Q3"] + "；買回 FY2023 1,500、FY2024 0.6、FY2025 2,290、2026 前九個月 973；2026-10 授權增加 1,230，截至 2026-10-29 剩餘約 2,000", "股數以 ke 推算買回價；DCF 每股價值用評價日股數，買回只影響 EPS 與現金餘額", "", N0)
inp("dil", "年度淨發行（股票薪酬）占股數", "%", 0.004, 0.007, 0.012, "Assumed", "2026 前九個月 RSU 歸屬 2.6、選擇權履約 2.4（合計約 5.0，占股數 0.7%；10-Q）", "", "", PCT)
inp("cogs_sh", "營業成本占總成本（營業成本＋營業費用）", "比例", None, "=h_cogs_25/(h_cogs_25+h_opex_25)", None, "Derived", SRC["R25Q4"] + "；1,328.9÷(1,328.9＋3,386.0)", "只決定營業成本與營業費用的切分，不影響營業利益", "", "0.0000")

sec("F. 目標價規則與同業")
inp("w_dcf", "目標價中 DCF 的權重（其餘＝同業 P/S 的 Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節（預設各半）", "", "", PCT)
inp("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "原則第 8 節（25／50／25）", "", "", PCT)
inp("tp_wB", "情境權重 B", "%", None, 0.50, None, "Assumed", "同上", "", "", PCT)
inp("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", "", "", PCT)
_PE = "StockAnalysis.com %s 統計頁（%s 收盤）"
inp("pe_p", "同業前瞻本益比 Palo Alto Networks（PANW）", "x", None, 78.70, None, "Interested-party", _PE % ("PANW", "2026-11-20"), "分母為共識 NTM EPS（資料商未標精確期間）；US GAAP；逾期（價格日與現價日相差超過 2 個交易日；對照列，不進目標價）", INC_DATA, "0.00")
inp("pe_z", "前瞻本益比 Zscaler（ZS；併購標的，不進中位）", "x", None, 39.22, None, "Interested-party", _PE % ("ZS", "2026-11-13"), "US GAAP；逾期", INC_DATA, "0.00")
inp("pe_c", "同業前瞻本益比 Check Point（CHKP）", "x", None, 13.75, None, "Interested-party", _PE % ("CHKP", "2026-11-16"), "US GAAP（以色列公司，申報 US GAAP）；逾期", INC_DATA, "0.00")
inp("pe_n", "同業前瞻本益比 CrowdStrike（CRWD）", "x", None, 135.67, None, "Interested-party", _PE % ("CRWD", "2026-11-25"), "US GAAP；逾期", INC_DATA, "0.00")
inp("pe_f", "FTNT 資料商前瞻本益比（展示；2026-11-13 價 127.22）", "x", None, 33.85, None, "Interested-party", SRC["SAS"], "只用於相對倍數展示與 Recon；價格日 2026-11-13（現價 " + ("%.2f" % PXCL) + "，此值未更新，逾期）", INC_DATA, "0.00")
inp("psd_pa", "同業 P/S 價格日：PANW", "日期", None, _d(PSDATES["PANW"]), None, "Derived", SRC["PS"], "目標價格日 " + PXD + "；本欄為資料檔實際價格日（工作單 G14 第 1 節：全批同日）", "", "yyyy-mm-dd")
inp("psd_c", "同業 P/S 價格日：CHKP", "日期", None, _d(PSDATES["CHKP"]), None, "Derived", SRC["PS"], "目標價格日 " + PXD + "；本欄為資料檔實際價格日（工作單 G14 第 1 節：全批同日）", "", "yyyy-mm-dd")
inp("psd_z", "P/S 價格日：ZS（併購標的，不進中位）", "日期", None, _d(PSDATES["ZS"]), None, "Derived", SRC["PS"], "目標價格日 " + PXD + "；本欄為資料檔實際價格日（工作單 G14 第 1 節：全批同日）", "", "yyyy-mm-dd")
inp("psd_cr", "同業 P/S 價格日：CRWD", "日期", None, _d(PSDATES["CRWD"]), None, "Derived", SRC["PS"], "目標價格日 " + PXD + "；本欄為資料檔實際價格日（工作單 G14 第 1 節：全批同日）", "", "yyyy-mm-dd")
inp("ps_date", "同業 P/S 最舊價格日", "日期", None, "=MIN(psd_pa,psd_c,psd_cr)", None, "Derived", SRC["PS"], "逾期以最舊價格日判定（第 15 條）", "", "yyyy-mm-dd")
_PSS = SRC["PS"] + "（%s；市值÷最新 TTM 營收；價格日 %s）"
def _nwd(a, b):  # 與工作表 NETWORKDAYS(a,b,感恩節)-1 同口徑（只扣週末與 2026-11-26）
    n = 0; x = a
    while x < b:
        x += datetime.timedelta(days=1); n += 1 if (x.weekday() < 5 and x != datetime.datetime(2026, 11, 26)) else 0
    return n
def _PSN(code):
    r = PSROW[code]; return "股數 %s 百萬；TTM 營收 %s 百萬（季末 %s）；資料檔備註：%s" % (r["股數（百萬）"], r["最新 TTM 營收（百萬）"], r["TTM 營收季末"], r["標記"].split("；")[-1][:90])
inp("ps_pa", "同業 P/S Palo Alto Networks（PANW）", "x", None, PSG["peers"]["PANW"], None, "Derived", _PSS % ("PANW", PSDATES["PANW"]) + ("；" + _PSN("PANW") if not STEP else ""), "股權口徑；價格日 " + PSDATES["PANW"] + "，與現價日相差 " + str(_nwd(_d(PSDATES["PANW"]), _d(PXD))) + " 個交易日；庫內 stale 欄：" + ("、".join(PSG["stale"]) or "無") + "；前一版（價格日 2026-11-24 至 11-27）" + {"PANW": "23.28", "CHKP": "6.23", "ZS": "11.65", "CRWD": "38.93"}["PANW"], "", "0.00")
inp("ps_c", "同業 P/S Check Point（CHKP）", "x", None, PSG["peers"]["CHKP"], None, "Derived", _PSS % ("CHKP", PSDATES["CHKP"]) + ("；" + _PSN("CHKP") if not STEP else ""), "股權口徑；價格日 " + PSDATES["CHKP"] + "，與現價日相差 " + str(_nwd(_d(PSDATES["CHKP"]), _d(PXD))) + " 個交易日；庫內 stale 欄：" + ("、".join(PSG["stale"]) or "無") + "；前一版（價格日 2026-11-24 至 11-27）" + {"PANW": "23.28", "CHKP": "6.23", "ZS": "11.65", "CRWD": "38.93"}["CHKP"], "", "0.00")
inp("ps_z", "對照：P/S Zscaler（ZS；最新收盤，含收購溢價，不進中位）", "x", None, ALTPS["ZS"], None, "Derived", _PSS.replace("/fortinet.csv", "/zscaler.csv") % ("ZS", PSDATES["ZS"]) + ("；" + _PSN("ZS") if not STEP else ""), "股權口徑；價格日 " + PSDATES["ZS"] + "，與現價日相差 " + str(_nwd(_d(PSDATES["ZS"]), _d(PXD))) + " 個交易日；庫內 stale 欄：" + ("、".join(PSG["stale"]) or "無") + "；前一版（價格日 2026-11-24 至 11-27）" + {"PANW": "23.28", "CHKP": "6.23", "ZS": "11.65", "CRWD": "38.93"}["ZS"], "", "0.00")
inp("ps_cr", "同業 P/S CrowdStrike（CRWD）", "x", None, PSG["peers"]["CRWD"], None, "Derived", _PSS % ("CRWD", PSDATES["CRWD"]) + ("；" + _PSN("CRWD") if not STEP else ""), "股權口徑；價格日 " + PSDATES["CRWD"] + "，與現價日相差 " + str(_nwd(_d(PSDATES["CRWD"]), _d(PXD))) + " 個交易日；庫內 stale 欄：" + ("、".join(PSG["stale"]) or "無") + "；前一版（價格日 2026-11-24 至 11-27）" + {"PANW": "23.28", "CHKP": "6.23", "ZS": "11.65", "CRWD": "38.93"}["CRWD"], "", "0.00")
inp("zs_un", "對照：Zscaler 公告前最後一日股價（2026-11-20）", "US$", None, 194.34, None, "Derived", "併購隱含價 260.41 ÷ 1.34（公司稱溢價約 34%）；ZS 8-K 附件 99.1（2026-11-23）https://www.sec.gov/Archives/edgar/data/0001713683/000119312526471211/d115803dex991.htm", "溢價為四捨五入，誤差約 ±0.5 美元；與 Zscaler 模型 dl_unaff 同值；只供 Val 頁對照，不進目標價", "", "0.00")
inp("panw_ttm", "對照：Palo Alto 近四季營收（到 2026-10-31；同業檔 P/S 的分母）", "US$M", None, 12451, None, "Interested-party", "software_ai/data/px/peer_fundamentals_20261223.csv（StockAnalysis，頁面 12.45B）", "資料商彙整；只供 Val 頁對照，不進目標價", "資料商彙整公司申報值，沒有直接利益，但可能有口徑差", "#,##0")
inp("cya_q", "對照：CyberArk 併入前單季營收（2025 第四季）", "US$M", None, 372.7, None, "Verified", "CyberArk 2025 年第四季財報 https://www.businesswire.com/news/home/20260204139598/en/", "只供 Val 頁對照，不進目標價", "", "0.0")
inp("cya_d", "對照：Palo Alto 近四季中未含 CyberArk 的天數（2025-11-01 至 2026-02-10）", "天", None, 102, None, "Derived", "交割日 2026-02-11 https://investors.paloaltonetworks.com/news-releases/news-release-details/palo-alto-networks-completes-acquisition-cyberark-secure--ai-era", "只供 Val 頁對照，不進目標價", "", "0")
inp("peer_alt", "同業是否把 Zscaler 放回（4 家；係數一併重算）", "開關", None, 0, 1, "Assumed", "0＝基準 3 家（剔除已宣布被併購的 Zscaler）；1＝放回 Zscaler，用最新收盤", "Zscaler 股價含收購溢價，且跟著收購方 CrowdStrike 走，不反映自身倍數（規格第 5 節第 6 條）", "", "0")
inp("rel_adj", "相對倍數調整係數（本公司 ÷ 同業中位數的歷史相對倍數；套用於同業 P/S 主腿）", "x", "=rel_lo", "=rel_med", "=rel_hi", "Derived", "共用庫 software_ai/data/relmult_hist/out/fortinet.json（" + RELJ["generated"] + "）的 geo_base；base_source：" + RELG["base_source"] + "；同業 " + "、".join(RELG["peers"]) + "；RelHist 頁逐點", "基準＝PS 與 PSG 兩讀數的幾何平均；低／高＝共用庫 sens.low／sens.high；ps_only、psg_only 另列 Sens 案；列入承重輸入（第 18 條）。庫內最近一季（2026-09-30）同業資料不足，讀數以截至 2026-06-30 為止的有效點計", "", "0.00")

sec("G. 只作對照的公司指引、目標與共識（不進模型；指引為 Interested-party，只作參照，不作基準值）")
for k, it, u, v, f in [
    ("g_rev_lo", "FY2026 營收指引（低；2026-10-28 新指引）", "US$M", 8125, N0), ("g_rev_hi", "FY2026 營收指引（高；新）", "US$M", 8215, N0),
    ("g_svc_lo", "FY2026 Service 營收指引（低；新）", "US$M", 5150, N0), ("g_svc_hi", "FY2026 Service 營收指引（高；新）", "US$M", 5170, N0),
    ("g_bill_lo", "FY2026 Billings 指引（低；新）", "US$M", 9568, N0), ("g_bill_hi", "FY2026 Billings 指引（高；新）", "US$M", 9718, N0),
    ("g_nm_lo", "FY2026 Non-GAAP 營業利益率指引（低；新）", "%", 0.365, PCT), ("g_nm_hi", "FY2026 Non-GAAP 營業利益率指引（高；新）", "%", 0.375, PCT),
    ("g_eps_lo", "FY2026 Non-GAAP 稀釋 EPS 指引（低；新）", "US$", 3.54, N2), ("g_eps_hi", "FY2026 Non-GAAP 稀釋 EPS 指引（高；新）", "US$", 3.58, N2),
    ("g_sh_lo", "FY2026 稀釋股數指引（低；新）", "百萬股", 741, N0), ("g_sh_hi", "FY2026 稀釋股數指引（高；新）", "百萬股", 743, N0),
    ("g_q4_rev_lo", "2026 Q4 營收指引（低）", "US$M", 2155, N0), ("g_q4_rev_hi", "2026 Q4 營收指引（高）", "US$M", 2245, N0),
    ("g_q4_bill_lo", "2026 Q4 Billings 指引（低）", "US$M", 2775, N0), ("g_q4_bill_hi", "2026 Q4 Billings 指引（高）", "US$M", 2925, N0),
    ("g_q4_nm_lo", "2026 Q4 Non-GAAP 營業利益率指引（低）", "%", 0.355, PCT), ("g_q4_nm_hi", "2026 Q4 Non-GAAP 營業利益率指引（高）", "%", 0.375, PCT),
    ("g_q4_eps_lo", "2026 Q4 Non-GAAP 稀釋 EPS 指引（低）", "US$", 0.93, N2), ("g_q4_eps_hi", "2026 Q4 Non-GAAP 稀釋 EPS 指引（高）", "US$", 0.95, N2)]:
    inp(k, it, u, None, v, None, "Interested-party", SRC["R26Q3"] + "；Financial Outlook（2026-10-28；取代 2026-07-29 指引）", "只作對照，不進模型", INC_CO + "；只作對照，不進模型", f)
for k, it, u, v, f in [
    ("g0_rev_lo", "FY2026 營收指引（低；2026-07-29 舊指引）", "US$M", 8020, N0), ("g0_rev_hi", "FY2026 營收指引（高；舊）", "US$M", 8180, N0),
    ("g0_svc_lo", "FY2026 Service 營收指引（低；舊）", "US$M", 5180, N0), ("g0_svc_hi", "FY2026 Service 營收指引（高；舊）", "US$M", 5220, N0),
    ("g0_bill_lo", "FY2026 Billings 指引（低；舊）", "US$M", 9350, N0), ("g0_bill_hi", "FY2026 Billings 指引（高；舊）", "US$M", 9550, N0),
    ("g0_eps_lo", "FY2026 Non-GAAP 稀釋 EPS 指引（低；舊）", "US$", 3.41, N2), ("g0_eps_hi", "FY2026 Non-GAAP 稀釋 EPS 指引（高；舊）", "US$", 3.47, N2),
    ("g0_nm_lo", "FY2026 Non-GAAP 營業利益率指引（低；舊）", "%", 0.35, PCT), ("g0_nm_hi", "FY2026 Non-GAAP 營業利益率指引（高；舊）", "%", 0.37, PCT),
    ("g3_rev_lo", "2026 Q3 營收指引（低；2026-07-29）", "US$M", 2010, N0), ("g3_rev_hi", "2026 Q3 營收指引（高）", "US$M", 2100, N0),
    ("g3_bill_lo", "2026 Q3 Billings 指引（低）", "US$M", 2250, N0), ("g3_bill_hi", "2026 Q3 Billings 指引（高）", "US$M", 2350, N0),
    ("g3_eps_lo", "2026 Q3 Non-GAAP 稀釋 EPS 指引（低）", "US$", 0.83, N2), ("g3_eps_hi", "2026 Q3 Non-GAAP 稀釋 EPS 指引（高）", "US$", 0.87, N2),
    ("g3_nm_lo", "2026 Q3 Non-GAAP 營業利益率指引（低）", "%", 0.35, PCT), ("g3_nm_hi", "2026 Q3 Non-GAAP 營業利益率指引（高）", "%", 0.37, PCT),
    ("g_f0_rev_lo", "FY2026 營收指引（低；2026-02-05 首次指引）", "US$M", 7500, N0), ("g_f0_rev_hi", "FY2026 營收指引（高；首次）", "US$M", 7700, N0),
    ("g_f1_rev_lo", "FY2026 營收指引（低；2026-05-06）", "US$M", 7710, N0), ("g_f1_rev_hi", "FY2026 營收指引（高；2026-05-06）", "US$M", 7870, N0)]:
    inp(k, it, u, None, v, None, "Interested-party", SRC["R26Q2"] + "；" + SRC["R26Q1"] + "；" + SRC["R25Q4"] + "（逐次指引）", "舊指引，只作新舊並列與季度實績對照，不進模型", INC_CO + "；只作對照，不進模型", f)
inp("cons_rev26", "共識 FY2026 營收", "US$M", None, 8170, None, "Interested-party", SRC["SA"], "43 家；頁面給 8.17 十億（四捨五入）；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N0)
inp("cons_eps26", "共識 FY2026 Non-GAAP EPS", "US$", None, 3.56, None, "Interested-party", SRC["SA"], "43 家；範圍 3.50–3.64；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N2)
inp("cons_rev27", "共識 FY2027 營收（頁面「Next Year」欄；表格欄位付費牆後）", "US$M", None, 9130, None, "Interested-party", SRC["SA"], "只有 9.13 十億（+11.71%）一個數字，家數與範圍未取得；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N0)
inp("cons_eps27", "共識 FY2027 Non-GAAP EPS（「Next Year」欄）", "US$", None, 3.90, None, "Interested-party", SRC["SA"], "同上；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N2)
inp("cons_tp", "賣方平均目標價（43 家）", "US$", 110, 144.68, 190, "Interested-party", SRC["SA"] + "（中位 140；頁面以 2026-11-25 收盤 134.96 為基準，預測資料更新日 2026-11-04）", "共識目標價的最低、最高只作對照；評等分布 6 強力買進、2 買進、30 持有、1 賣出、4 強力賣出", INC_SELL + "；只作對照，不進模型", N2)

# ====================================================================== 歷史（Hist 頁）
# 鍵: (項目, 單位, {年: 值}, 標記, 來源縮寫, 誘因)；Hist 頁欄：FY2021–FY2025
def H(d): return {2021 + i: v for i, v in enumerate(d) if v is not None}
HIST = [
 ("prod", "Product 營收", "US$M", H([1255.0, 1780.5, 1927.3, 1908.7, 2218.4]), "Verified", "K25", ""),
 ("svc", "Service 營收", "US$M", H([2087.2, 2636.9, 3377.5, 4047.1, 4581.2]), "Verified", "K25", ""),
 ("rev", "合併營收", "US$M", H([3342.2, 4417.4, 5304.8, 5955.8, 6799.6]), "Verified", "K25", ""),
 ("secsub", "其中 Security subscription", "US$M", H([1125.0, 1427.0, 1898.1, 2316.7, 2633.2]), "Verified", "K25", ""),
 ("tsup", "其中 Technical support and other", "US$M", H([962.2, 1209.9, 1479.4, 1730.4, 1948.0]), "Verified", "K25", ""),
 ("cogs", "營業成本", "US$M", H([783.0, 1084.9, 1237.2, 1157.6, 1328.9]), "Verified", "K25", ""),
 ("opex", "營業費用（含智慧財產權利益）", "US$M", H([1908.8, 2362.9, 2826.5, 2994.8, 3386.0]), "Verified", "K25", ""),
 ("ebit", "GAAP 營業利益", "US$M", H([650.4, 969.6, 1241.1, 1803.4, 2084.7]), "Verified", "K25", ""),
 ("ii", "利息收入", "US$M", H([4.5, 17.4, 119.7, 155.2, 162.3]), "Verified", "K25", ""),
 ("ie", "利息支出（正值）", "US$M", H([14.9, 18.0, 21.0, 20.0, 20.1]), "Verified", "K25", ""),
 ("oth", "其他收入（淨額；利息收支、其他收支與權益法投資損益）", "US$M", {2024: 225.7, 2025: 207.8}, "Derived", "K25", "利息收入－利息支出＋其他收入淨額＋權益法損益：2025 為 162.3−20.1＋55.3＋10.3；2024 為 155.2−20.0＋119.9−29.4"),
 ("pti", "稅前利益（含權益法投資損益）", "US$M", {2024: 2029.1, 2025: 2292.5}, "Derived", "K25", "報表稅前利益（權益法前）2,058.5／2,282.2 加權益法損益 −29.4／＋10.3"),
 ("tax", "所得稅費用", "US$M", H([14.1, 30.8, 143.8, 283.9, 439.1]), "Verified", "K25", ""),
 ("ni", "GAAP 淨利（歸屬 Fortinet）", "US$M", H([606.8, 857.3, 1147.8, 1745.2, 1853.4]), "Verified", "K25", ""),
 ("eps", "GAAP 稀釋 EPS", "US$", H([0.73, 1.06, 1.46, 2.26, 2.42]), "Verified", "K25", ""),
 ("shdil", "GAAP 稀釋加權股數", "百萬股", H([835.3, 805.3, 788.2, 771.9, 764.6]), "Verified", "K25", ""),
 ("ngebit", "Non-GAAP 營業利益", "US$M", {2022: 1208.1, 2023: 1507.0, 2024: 2085.3, 2025: 2412.7}, "Interested-party", "R25Q4", INC_CO),
 ("ngni", "Non-GAAP 淨利", "US$M", {2022: 961.6, 2023: 1285.6, 2024: 1832.9, 2025: 2107.1}, "Interested-party", "R25Q4", INC_CO),
 ("ngeps", "Non-GAAP 稀釋 EPS", "US$", {2022: 1.19, 2023: 1.63, 2024: 2.37, 2025: 2.76}, "Interested-party", "R25Q4", INC_CO),
 ("sbc", "SBC（non-GAAP 營業利益調節項）", "US$M", {2022: 219.8, 2023: 251.6, 2024: 260.2, 2025: 282.1}, "Interested-party", "R25Q4", INC_CO),
 ("amort", "收購無形資產攤銷（調節項）", "US$M", {2022: 23.3, 2023: 18.9, 2024: 23.1, 2025: 50.7}, "Interested-party", "R25Q4", INC_CO),
 ("lit", "訴訟相關費用（調節項）", "US$M", {2023: 0.0, 2024: 3.2, 2025: 5.6}, "Interested-party", "R25Q4", INC_CO),
 ("ipg", "智慧財產權事項利益（營業費用內的收益，調節時扣除）", "US$M", H([4.6, 4.6, 4.6, 4.6, 10.4]), "Verified", "K25", ""),
 ("da", "折舊與攤銷（現金流量表）", "US$M", H([84.4, 104.3, 113.4, 122.8, 152.0]), "Verified", "K25", ""),
 ("cx", "資本支出（購置不動產及設備）", "US$M", H([295.9, 281.2, 204.1, 378.9, 364.8]), "Verified", "K25", ""),
 ("ocf", "營業活動現金流", "US$M", H([1499.7, 1730.6, 1935.5, 2258.1, 2590.6]), "Verified", "K25", ""),
 ("fcf", "自由現金流（公司定義：OCF − 資本支出 − IP 事項收入）", "US$M", H([1203.8, 1449.4, 1731.4, 1879.2, 2211.8]), "Interested-party", "R25Q4", INC_CO),
 ("cash", "現金及約當現金（年底）", "US$M", {2022: 1682.9, 2023: 1397.9, 2024: 2875.9, 2025: 2495.3}, "Verified", "R25Q4", ""),
 ("sti", "短期投資（年底）", "US$M", {2022: 502.6, 2023: 1021.5, 2024: 1190.6, 2025: 1087.2}, "Verified", "R25Q4", ""),
 ("lti", "長期投資（年底）", "US$M", {2024: 0.0, 2025: 339.7}, "Verified", "R25Q4", ""),
 ("debt", "債務本金（年底；2026 與 2031 年票據各 500）", "US$M", {2024: 1000.0, 2025: 1000.0}, "Verified", "Q25Q3", ""),
 ("intang", "其他無形資產淨額（年底；不含商譽）", "US$M", {2024: 115.0, 2025: 97.3}, "Verified", "Q26Q3", ""),
 ("bill", "Billings（營收＋遞延收入變動，公司定義）", "US$M", H([4181.4, 5594.0, 6399.5, 6532.5, 7553.7]), "Interested-party", "R25Q4", INC_CO + "；非 GAAP 指標"),
 ("dr", "遞延收入合計（年底）", "US$M", {2022: 4640.3, 2023: 5735.0, 2024: 6360.9, 2025: 7115.8}, "Verified", "R25Q4", ""),
 ("hc", "員工人數（年底）", "人", {2022: 12595, 2023: 13568, 2024: 14138, 2025: 15109}, "Verified", "K25", ""),
]
HIST_KEYS = {h[0] for h in HIST}
EXTRA_HIST = [("cashinv", "現金、短期與長期投資（年底）", "US$M", {2024: "=h_cash_24+h_sti_24+h_lti_24", 2025: "=h_cash_25+h_sti_25+h_lti_25"}, "Derived", "公式", "")]
QDATA = {  # FY2025 四季（Q1–Q4）：Q1、Q2 取自 2026 年新聞稿的上年同期欄，Q3 取 10-Q，Q4 取 FY2025 Q4 新聞稿
 "prod": (459.1, 508.9, 559.3, 691.1), "svc": (1080.6, 1121.1, 1165.6, 1213.9), "rev": (1539.7, 1630.0, 1724.9, 1905.0),
 "ebit": (453.8, 458.0, 547.3, 625.6), "ngebit": (526.2, 539.8, 636.8, 709.9), "bill": (1597.2, 1778.4, 1807.7, 2370.4),
}
Q26 = {  # 2026 Q1–Q3
 "prod": (645.1, 773.0, 765.0), "svc": (1204.5, 1274.9, 1313.4), "rev": (1849.6, 2047.9, 2078.4),
 "ebit": (580.0, 689.3, 704.3), "ngebit": (662.1, 778.7, 793.8), "bill": (2085.3, 2372.1, 2336.3),
}
QSRC = ("Fortinet 各季新聞稿與 10-Q：2025 Q1、Q2 取自 2026 Q1 新聞稿 " + SRC["R26Q1"] + " 與 2026 Q2 新聞稿 " + SRC["R26Q2"] + " 的上年同期欄；2025 Q3 取 " + SRC["Q25Q3"] + "；"
        "2025 Q4 取 " + SRC["R25Q4"] + "；2026 Q3 取 " + SRC["Q26Q3"])
TKT = ["Luna", "Terra", "Sol", "Astra"]
def tkv(name):
    return TK["items"][name]["values"]

# ====================================================================== 2026 前九個月與 Q3 單季資料（模組層級，供 make_research.py 重用）
INC_CO_ = INC_CO
QROWS = [
 ("prod", "Product 營收", "US$M", 1527.3, 2183.1, True, "Verified", ""), ("svc", "Service 營收", "US$M", 3367.3, 3792.8, True, "Verified", ""),
 ("secsub", "Security subscription", "US$M", 1939.5, 2177.3, True, "Verified", ""), ("tsup", "Technical support and other", "US$M", 1427.8, 1615.5, True, "Verified", ""),
 ("rev", "合併營收", "US$M", 4894.6, 5975.9, True, "Verified", ""), ("cogs", "營業成本", "US$M", 939.7, 1206.7, True, "Verified", ""),
 ("opex", "營業費用", "US$M", 2495.8, 2795.6, True, "Verified", ""), ("ebit", "GAAP 營業利益", "US$M", 1459.1, 1973.6, True, "Verified", ""),
 ("ngebit", "Non-GAAP 營業利益（三季單季相加）", "US$M", 1702.8, 2234.6, True, "Interested-party", INC_CO),
 ("sbc", "SBC（10-Q 股權獎酬附註合計；與調節表一致）", "US$M", 209.0, 236.0, True, "Interested-party", INC_CO),
 ("tax", "所得稅費用", "US$M", 294.3, 356.5, True, "Verified", ""), ("pti", "稅前利益（含權益法投資損益；＝淨利＋所得稅，Derived）", "US$M", 1641.7, 2132.8, True, "Derived", "損益表：稅前利益（權益法前）1,631.4／2,131.8 加權益法損益 10.3／1.0"),
 ("oth", "其他收入（淨額；＝稅前利益 − GAAP 營業利益，含利息收支、其他收支與權益法損益；Derived）", "US$M", 182.6, 159.2, True, "Derived", "上列相減；9M 2026 其中利息收入 108.8、其他收入淨額 59.8"),
 ("ii", "利息收入", "US$M", 130.0, 108.8, True, "Verified", ""), ("ie", "利息支出", "US$M", 15.7, 10.4, True, "Verified", ""),
 ("ni", "GAAP 淨利", "US$M", 1347.4, 1776.3, True, "Verified", ""), ("da", "折舊與攤銷", "US$M", 112.5, 120.6, True, "Verified", ""),
 ("ocf", "營業活動現金流", "US$M", 1970.4, 3066.7, True, "Verified", ""), ("cx", "資本支出", "US$M", 322.0, 212.8, True, "Verified", ""),
 ("fcf", "自由現金流（公司定義）", "US$M", 1634.4, 2836.9, True, "Interested-party", INC_CO),
 ("bill", "Billings（公司定義）", "US$M", 5183.3, 6793.7, True, "Interested-party", INC_CO + "；非 GAAP 指標"),
 ("shdil", "GAAP 稀釋加權股數", "百萬股", 770.2, 741.7, False, "Verified", ""),
 ("rpo", "RPO（期末；2025 為 2025-09-30）", "US$B", 6.72, 7.98, False, "Verified", "10-Q 履約義務附註"),
 ("hc", "員工人數（期末；2025 為 2025-09-30）", "人", 15015, 15540, False, "Verified", "10-Q MD&A"),
 ("cash", "現金及約當現金（期末）", "US$M", None, 3750.6, False, "Verified", ""), ("sti", "短期投資（期末）", "US$M", None, 1048.4, False, "Verified", ""),
 ("lti", "長期投資（期末）", "US$M", None, 519.4, False, "Verified", ""), ("dr", "遞延收入合計（期末）", "US$M", 6650.4, 7934.4, False, "Verified", "上年同日取自 2025-09-30 10-Q"),
 ("intang", "其他無形資產淨額（期末）", "US$M", None, 74.4, False, "Verified", ""),
]

Q3ROWS = [
        ("prod", "Product 營收", "US$M", 559.3, 765.0, "Verified", ""), ("svc", "Service 營收", "US$M", 1165.6, 1313.4, "Verified", ""),
        ("secsub", "Security subscription", "US$M", 672.0, 753.6, "Verified", ""), ("tsup", "Technical support and other", "US$M", 493.6, 559.8, "Verified", ""),
        ("rev", "合併營收", "US$M", 1724.9, 2078.4, "Verified", ""), ("ebit", "GAAP 營業利益", "US$M", 547.3, 704.3, "Verified", ""),
        ("ngebit", "Non-GAAP 營業利益", "US$M", 636.8, 793.8, "Interested-party", INC_CO), ("sbc", "SBC（調節項）", "US$M", 72.2, 82.0, "Interested-party", INC_CO),
        ("amort", "收購無形資產攤銷（調節項）", "US$M", 13.1, 8.9, "Interested-party", INC_CO), ("bill", "Billings（公司定義）", "US$M", 1807.7, 2336.3, "Interested-party", INC_CO + "；非 GAAP 指標"),
        ("ngeps", "Non-GAAP 稀釋 EPS", "US$", 0.74, 0.91, "Interested-party", INC_CO), ("shdil", "GAAP 稀釋加權股數", "百萬股", 761.2, 742.6, "Verified", ""),
        ("pgm", "Product 毛利率（GAAP）", "%", 0.677, 0.644, "Verified", "10-Q MD&A（Product 毛利 378.6÷559.3；492.4÷765.0）"),
        ("sgm", "Service 毛利率（GAAP）", "%", 0.870, 0.874, "Verified", "10-Q MD&A（Service 毛利 1,014.6÷1,165.6；1,148.5÷1,313.4）")]

# ====================================================================== 工作表與寫入輔助
def fmt_cell(c, f):
    if f: c.number_format = f
def bname(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)

def build(ov=None, sens=None, fp=None, rec_tp=None, build_id="BUILD"):
    """建一本活頁簿。ov＝覆寫 In 基準值（Sens 整本重算用）；sens＝敏感度結果（成品用）；fp／rec_tp＝記錄的指紋與基準加權目標價。"""
    ov = ov or {}
    wb = openpyxl.Workbook(); wb.remove(wb.active)
    names = ["README", "In", "Q", "Hist", "TK", "PL", "PL_A", "PL_C", "Val", "RevDCF", "Recon", "Sens", "RelHist", "Sources"]
    S = {n: wb.create_sheet(n) for n in names}
    # ---------------- In
    ws = S["In"]
    ws["A1"] = "In — 輸入（藍字；基準欄 E 進主模型；D 敏感度低、F 敏感度高，只用於 Sens 頁，不進目標價）"
    ws["A2"] = "研究包：software_ai/fortinet/data/（research_fortinet.md、facts_fortinet.csv）；每列單一主要標記（Verified／Interested-party／Analogy／Assumed／Derived）；本版未做先驗（工作單 G 節：先驗跳過）。"
    for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列；混合來源列寫其他欄位）"]):
        c = ws.cell(3, j + 1, h); c.font = BOLD
    r = 4; INROW = {}
    for it in IN:
        if it[0] == "sec":
            ws.cell(r, 1, it[1]).font = BOLD; r += 1; continue
        k, item, unit, lo, base, hi, tag, src, note, inc, f = it
        INROW[k] = r
        ws.cell(r, 1, k); ws.cell(r, 2, item); ws.cell(r, 3, unit)
        b = ov.get(k, base)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            c = ws.cell(r, col, v); c.font = BLUE; fmt_cell(c, f)
        ws.cell(r, 7, tag); ws.cell(r, 8, src); ws.cell(r, 9, note); ws.cell(r, 10, inc)
        if tag == "Assumed" and k in ("w_dcf", "tp_wA", "tp_wB", "tp_wC"): ws.cell(r, 5).fill = YELLOW
        r += 1
    for k, rr in INROW.items(): bname(wb, k, f"In!$E${rr}")
    # 情境驅動對照
    r += 1; ws.cell(r, 1, "J. 情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）"]): ws.cell(r, j + 1, h).font = BOLD
    ws.cell(r, 8, "說明").font = BOLD
    r += 1
    for k, item, unit, trip, why in [
        ("n32", "受保護代理身分數 FY2032", "個", ("P_n32_A", "P_n32_B", "P_n32_C"), "引用 In 頁 P_n32_A／P_n32_B／P_n32_C；分化依據：代理身分與 AI 基礎設施流量是否被另行計價（unit_economics P_n32 區間 0.20–3.00），無直接量測，Assumed"),
        ("m32", "模組加購 FY2032", "%", ("P_m32_A", "P_m32_B", "P_m32_C"), "引用 In 頁 P_m32_A／P_m32_B／P_m32_C；分化依據：Unified SASE、SecOps 等加購是否帶動平台化（P_m32 區間 3–25%）"),
        ("e32", "AI 原生競爭價格侵蝕 FY2032", "%", ("P_e32_A", "P_e32_B", "P_e32_C"), "引用 In 頁 P_e32_A／P_e32_B／P_e32_C；分化依據：基礎安全功能是否被網路設備商、模型商與雲端大廠內建（P_e32 區間 0–15%）"),
        ("k32", "AI 資安分析次數 FY2032", "次/年", ("P_k32_A", "P_k32_B", "P_k32_C"), "引用 In 頁 P_k32_A／P_k32_B／P_k32_C；分化依據：代理活動量（影響推論成本，方向與營收增量同向）"),
        ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC"), "引用 In 頁 tp_wA／tp_wB／tp_wC；情境名稱依 AI 對資安單位經濟的方向，不暗示機率；單位數成長（gu_26、gu_32）、Product 路徑（gq_4、gp_27、gp_32）三情境相同：無機制與證據支持分化，寫明不分化")]:
        ws.cell(r, 1, k); ws.cell(r, 2, item); ws.cell(r, 3, unit)
        for j, kk in enumerate(trip): ws.cell(r, 4 + j, f"=E{INROW[kk]}")
        ws.cell(r, 8, why); r += 1
    for col, w in zip("ABCDEFGHIJ", (14, 52, 10, 11, 12, 11, 16, 60, 70, 40)): ws.column_dimensions[col].width = w
    global INLAST
    INLAST = r
    # ---------------- Hist
    wh = S["Hist"]
    wh["A1"] = "Hist — 歷史財務（US$M，會計年度＝曆年，1 月 1 日至 12 月 31 日）；公式只引用本頁儲存格（定義名稱 h_<鍵>_<年>）"
    for j, h in enumerate(["鍵", "項目", "單位", "FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "標記", "來源", "來源誘因"]): wh.cell(3, j + 1, h).font = BOLD
    r = 4
    for k, item, unit, vals, tag, src, inc in HIST + EXTRA_HIST:
        wh.cell(r, 1, k); wh.cell(r, 2, item); wh.cell(r, 3, unit)
        for y, v in vals.items():
            c = wh[f"{HC[y]}{r}"]; c.value = v; c.font = BLUE if not (isinstance(v, str) and v.startswith("=")) else Font(color="000000")
            c.number_format = "#,##0.0##"
            bname(wb, f"h_{k}_{str(y)[2:]}", f"Hist!${HC[y]}${r}")
        wh.cell(r, 9, tag); wh.cell(r, 10, SRC.get(src, src)); wh.cell(r, 11, inc); r += 1
    # ---- 2026 前九個月與 TTM：D＝9M 2025，E＝9M 2026，F＝年增，G＝FY2025，H＝TTM＝G−D＋E
    rr = r + 1
    wh.cell(rr, 1, "2026 前九個月（2026-01-01 至 2026-09-30）與 TTM（至 2026-09-30）：實績來自 10-Q（2026-10）與 8-K 新聞稿（2026-10-28）；TTM＝FY2025 − 9M 2025 ＋ 9M 2026（Derived）；定義名稱 h_n25_<鍵>（9M 2025）、h_n26_<鍵>（9M 2026）、h_ttm_<鍵>").font = BOLD; rr += 1
    for j, h in enumerate(["鍵", "項目", "單位", "9M 2025", "9M 2026", "年增", "FY2025", "TTM", "標記", "來源", "來源誘因"]): wh.cell(rr, j + 1, h).font = BOLD
    rr += 1
    SQ = SRC["Q26Q3"] + "（9 個月欄與上年同期欄）；" + SRC["R26Q3"]
    # (鍵, 項目, 單位, 9M 2025, 9M 2026, 是否有 FY2025 全年值（流量）, 標記, 誘因)
    for k, item, unit, qp, qc, flow, tag, inc in QROWS:
        wh.cell(rr, 1, k); wh.cell(rr, 2, item); wh.cell(rr, 3, unit)
        if qp is not None:
            c = wh.cell(rr, 4, qp); c.font = BLUE; c.number_format = "#,##0.0##"; bname(wb, f"h_n25_{k}", f"Hist!$D${rr}")
        c = wh.cell(rr, 5, qc); c.font = BLUE; c.number_format = "#,##0.0##"; bname(wb, f"h_n26_{k}", f"Hist!$E${rr}")
        if qp not in (None, 0): wh.cell(rr, 6, f"=E{rr}/D{rr}-1").number_format = "0.0%"
        if flow:
            wh.cell(rr, 7, f"=h_{k}_25").number_format = "#,##0.0##"
            wh.cell(rr, 8, f"=G{rr}-D{rr}+E{rr}").number_format = "#,##0.0##"; bname(wb, f"h_ttm_{k}", f"Hist!$H${rr}")
        wh.cell(rr, 9, tag); wh.cell(rr, 10, SQ); wh.cell(rr, 11, inc); rr += 1
    for k2, lab, f in (("ttm_ngm", "TTM Non-GAAP 營業利益率", "=h_ttm_ngebit/h_ttm_rev"), ("ttm_sbc", "TTM SBC ÷ 營收", "=h_ttm_sbc/h_ttm_rev"),
                       ("ttm_fcfm", "TTM 自由現金流率（公司定義）", "=h_ttm_fcf/h_ttm_rev"), ("ttm_g", "TTM 營收年增（TTM ÷ 上一個 TTM − 1；上一個 TTM＝FY2024 − 9M 2024 ＋ 9M 2025）", "=h_ttm_rev/(h_rev_24-4295.7+h_n25_rev)-1")):
        wh.cell(rr, 1, k2); wh.cell(rr, 2, lab); wh.cell(rr, 3, "%"); wh.cell(rr, 8, f).number_format = "0.0%"
        wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相除；9M 2024 營收 4,295.7 取自 2025 Q3 10-Q" if k2 == "ttm_g" else "上列相除"); rr += 1
    wh.cell(rr, 1, "check_ttm"); wh.cell(rr, 2, "檢查：TTM Product＋Service − TTM 合併營收；Security subscription＋Technical support and other − Service"); wh.cell(rr, 3, "US$M")
    wh.cell(rr, 8, "=h_ttm_prod+h_ttm_svc-h_ttm_rev").number_format = "0.0"; wh.cell(rr, 7, "=h_ttm_secsub+h_ttm_tsup-h_ttm_svc").number_format = "0.0"
    wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相加減（應為 0；G 欄為子線檢查）"); rr += 1
    wh.cell(rr, 1, "check_9m"); wh.cell(rr, 2, "檢查：9M 2026 Product＋Service − 合併營收（E）；營收 − 營業成本 − 營業費用 − GAAP 營業利益（F）；Security subscription＋Technical support and other − Service（G）"); wh.cell(rr, 3, "US$M")
    wh.cell(rr, 5, "=h_n26_prod+h_n26_svc-h_n26_rev").number_format = "0.0"; wh.cell(rr, 6, "=h_n26_rev-h_n26_cogs-h_n26_opex-h_n26_ebit").number_format = "0.0"
    wh.cell(rr, 7, "=h_n26_secsub+h_n26_tsup-h_n26_svc").number_format = "0.0"
    wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相加減（三格皆應為 0）"); rr += 2
    # ---- 2026 Q3 單季：D＝Q3 2025，E＝Q3 2026
    wh.cell(rr, 1, "2026 年第三季（2026-07-01 至 2026-09-30）單季：8-K 新聞稿與 10-Q；定義名稱 h_q325_<鍵>（Q3 2025）、h_q326_<鍵>（Q3 2026）").font = BOLD; rr += 1
    for j, h in enumerate(["鍵", "項目", "單位", "Q3 2025", "Q3 2026", "年增", None, None, "標記", "來源", "來源誘因"]):
        if h: wh.cell(rr, j + 1, h).font = BOLD
    rr += 1
    for k, item, unit, qp, qc, tag, inc in Q3ROWS:
        wh.cell(rr, 1, k); wh.cell(rr, 2, item); wh.cell(rr, 3, unit)
        c = wh.cell(rr, 4, qp); c.font = BLUE; c.number_format = "0.0%" if unit == "%" else "#,##0.0##"; bname(wb, f"h_q325_{k}", f"Hist!$D${rr}")
        c = wh.cell(rr, 5, qc); c.font = BLUE; c.number_format = "0.0%" if unit == "%" else "#,##0.0##"; bname(wb, f"h_q326_{k}", f"Hist!$E${rr}")
        if unit != "%": wh.cell(rr, 6, f"=E{rr}/D{rr}-1").number_format = "0.0%"
        wh.cell(rr, 9, tag); wh.cell(rr, 10, SRC["R26Q3"] + "；" + SRC["Q26Q3"]); wh.cell(rr, 11, inc); rr += 1
    for col, w in zip("ABCDEFGHIJK", (10, 40, 8, 11, 11, 11, 11, 11, 16, 90, 40)): wh.column_dimensions[col].width = w
    # ---------------- Q（FY2025 四季；2026 Q1–Q3）
    wq = S["Q"]
    wq["A1"] = "Q — FY2025 四季（Q1＝2025-01 至 03；Q4＝2025-10 至 12）與 2026 Q1–Q3；分部對帳"
    hdrs = ["項目", "單位", "Q1", "Q2", "Q3", "Q4", "四季合計", "FY2025 全年", "合計−全年", "標記", "來源", "來源誘因"]
    for j, h in enumerate(hdrs): wq.cell(3, j + 1, h).font = BOLD
    def qrow(r, label, unit, vals, fy, tag, src, inc="", fmtq="#,##0.0"):
        wq.cell(r, 1, label); wq.cell(r, 2, unit)
        for j, v in enumerate(vals): c = wq.cell(r, 3 + j, v); c.font = BLUE; c.number_format = fmtq
        wq.cell(r, 7, f"=SUM(C{r}:F{r})").number_format = fmtq
        if fy is not None: wq.cell(r, 8, fy).number_format = fmtq; wq.cell(r, 9, f"=G{r}-H{r}").number_format = "0.0"
        wq.cell(r, 10, tag); wq.cell(r, 11, src); wq.cell(r, 12, inc)
    qrow(4, "Product", "US$M", QDATA["prod"], "=h_prod_25", "Verified", QSRC)
    qrow(5, "Service", "US$M", QDATA["svc"], "=h_svc_25", "Verified", QSRC)
    qrow(6, "合併營收（公司揭露）", "US$M", QDATA["rev"], "=h_rev_25", "Verified", QSRC)
    for _k, _r in (("prod", 4), ("svc", 5), ("rev", 6), ("ngebit", 9)): bname(wb, f"h_q425_{_k}", f"Q!$F${_r}")
    wq.cell(7, 1, "檢查：Product＋Service－合併營收")
    for j in range(4): wq.cell(7, 3 + j, f"={CL(3+j)}4+{CL(3+j)}5-{CL(3+j)}6")
    wq.cell(7, 7, "=G4+G5-G6"); wq.cell(7, 10, "Derived"); wq.cell(7, 11, "同列相減")
    qrow(8, "GAAP 營業利益", "US$M", QDATA["ebit"], "=h_ebit_25", "Verified", QSRC)
    qrow(9, "Non-GAAP 營業利益", "US$M", QDATA["ngebit"], "=h_ngebit_25", "Interested-party", QSRC, INC_CO)
    qrow(10, "Billings（公司定義）", "US$M", QDATA["bill"], "=h_bill_25", "Interested-party", QSRC, INC_CO + "；非 GAAP 指標")
    wq.cell(11, 1, "檢查：四季合計與全年差（Product、Service、合併營收）")
    wq.cell(11, 3, "=I4"); wq.cell(11, 4, "=I5"); wq.cell(11, 5, "=I6")
    wq.cell(11, 10, "Derived"); wq.cell(11, 11, "上方各列「合計−全年」")
    wq.cell(13, 1, "2026 年 Q1–Q3（Q4 尚未公布）").font = BOLD
    for j, h in enumerate(["項目", "單位", "Q1", "Q2", "Q3", "Q4", "三季合計", "9M 2026（Hist 頁）", "合計−9M", "標記", "來源", "來源誘因"]): wq.cell(14, j + 1, h).font = BOLD
    def q26(r, label, key, hkey, tag, inc=""):
        wq.cell(r, 1, label); wq.cell(r, 2, "US$M")
        for j, v in enumerate(Q26[key]): c = wq.cell(r, 3 + j, v); c.font = BLUE; c.number_format = "#,##0.0"
        wq.cell(r, 7, f"=SUM(C{r}:E{r})").number_format = "#,##0.0"
        if hkey: wq.cell(r, 8, f"={hkey}").number_format = "#,##0.0"; wq.cell(r, 9, f"=G{r}-H{r}").number_format = "0.0"
        wq.cell(r, 10, tag); wq.cell(r, 11, QSRC); wq.cell(r, 12, inc)
    q26(15, "Product", "prod", "h_n26_prod", "Verified"); q26(16, "Service", "svc", "h_n26_svc", "Verified"); q26(17, "合併營收", "rev", "h_n26_rev", "Verified")
    wq.cell(18, 1, "檢查：Product＋Service－合併營收")
    for j in range(3): wq.cell(18, 3 + j, f"={CL(3+j)}15+{CL(3+j)}16-{CL(3+j)}17")
    wq.cell(18, 10, "Derived"); wq.cell(18, 11, "同列相減")
    q26(19, "GAAP 營業利益", "ebit", "h_n26_ebit", "Verified"); q26(20, "Non-GAAP 營業利益", "ngebit", "h_n26_ngebit", "Interested-party", INC_CO)
    q26(21, "Billings（公司定義）", "bill", "h_n26_bill", "Interested-party", INC_CO + "；非 GAAP 指標")
    wq.cell(22, 1, "檢查：三季合計與 9M 2026 差（Product、Service、合併營收）")
    wq.cell(22, 3, "=I15"); wq.cell(22, 4, "=I16"); wq.cell(22, 5, "=I17"); wq.cell(22, 10, "Derived"); wq.cell(22, 11, "上方各列「合計−9M」")
    wq.column_dimensions["A"].width = 52
    # ---------------- TK（Tokenomics 快照）
    wt = S["TK"]
    src = TK["source"]
    wt["A1"] = f"TK — Tokenomics 快照 {src['version']}（commit {src['commit'][:10]}；擷取 {src['extractedAt']}；檔案 {src['file']}；讀自 software_ai/fortinet/data/tokenomics_snapshot_v22.0.json，不自行估 token 價格）"
    wt["A2"] = "推論成本只讀契約名稱 IF_PriceRef_<層級>（市場價）、IF_TaskSucc_<層級>、IF_TaskTok*；全成本 IF_FullCost_<層級>（GB300 基準）只作「模型商自己做這件事的成本下限」對照。"
    for j, h in enumerate(["項目", "契約名稱", "Luna（1）", "Terra（2）", "Sol（3）", "Astra（4）", "單位"]): wt.cell(3, j + 1, h).font = BOLD
    wt.cell(4, 1, "參考請求混合 $/M（市場價）"); wt.cell(4, 2, "IF_PriceRef_<層級>"); wt.cell(4, 7, "US$/百萬 token")
    wt.cell(5, 1, "成功率 p（任務 3）"); wt.cell(5, 2, "IF_TaskSucc_<層級>[3]"); wt.cell(5, 7, "比例")
    wt.cell(6, 1, "全成本 $/M（GB300 基準；對照下限）"); wt.cell(6, 2, "IF_FullCost_<層級>"); wt.cell(6, 7, "US$/百萬 token")
    for j, t in enumerate(TKT):
        wt.cell(4, 3 + j, tkv(f"IF_PriceRef_{t}")); wt.cell(5, 3 + j, tkv(f"IF_TaskSucc_{t}")[2]); wt.cell(6, 3 + j, tkv(f"IF_FullCost_{t}")["GB300 NVL72"]["基準"])
    wt.cell(7, 1, "任務 3 每次嘗試 token 數（新鮮輸入＋快取輸入＋decode）"); wt.cell(7, 2, "IF_TaskTokFresh／Cached／Dec [3]")
    wt.cell(7, 3, tkv("IF_TaskTokFresh")[2] + tkv("IF_TaskTokCached")[2] + tkv("IF_TaskTokDec")[2]); wt.cell(7, 7, "token")
    wt.cell(8, 1, "每成功任務推論成本，市場價（FY2026 參考工作負載，未乘 ovh）"); wt.cell(8, 7, "US$/次")
    wt.cell(9, 1, "每成功任務推論成本，全成本對照（模型商自做的下限）"); wt.cell(9, 7, "US$/次")
    for j in range(4):
        L = CL(3 + j)
        wt[f"{L}8"] = f"=$C$7/1000000*{L}4/{L}5"; wt[f"{L}9"] = f"=$C$7/1000000*{L}6/{L}5"
    wt.cell(10, 1, "市場價 ÷ 全成本");
    for j in range(4): wt[f"{CL(3+j)}10"] = f"={CL(3+j)}8/{CL(3+j)}9"
    wt.cell(11, 1, "取用層級的每成功任務推論成本（市場價）"); wt["C11"] = "=INDEX(C8:F8,P_tier)"; wt.cell(11, 7, "US$/次")
    wt.cell(12, 1, "取用層級的全成本對照"); wt["C12"] = "=INDEX(C9:F9,P_tier)"; wt.cell(12, 7, "US$/次")
    wt.column_dimensions["A"].width = 60; wt.column_dimensions["B"].width = 30
    bname(wb, "tk_cps", "TK!$C$11")
    # ---------------- 情境頁
    RW = {}
    for sh, sc in (("PL", "B"), ("PL_A", "A"), ("PL_C", "C")):
        RW[sh] = scenario(wb, S[sh], sc)
    # ---------------- Val / RevDCF / Recon / Sens / README / Sources
    VR = valuation(wb, S, RW)
    global RW_REV, RW_RC
    RW_REV = revdcf(wb, S["RevDCF"], RW["PL"], VR)
    RW_RC = recon(wb, S["Recon"], RW["PL"], VR)
    sensitivity(wb, S["Sens"], VR, sens, fp, rec_tp, build_id)
    readme(wb, S["README"], RW, VR, build_id, sens)
    relhist(wb, S["RelHist"])
    sources(S["Sources"])
    split_long_literals(wb)
    wb._rw = RW; wb._vr = VR; wb._inrow = INROW
    return wb


def split_long_literals(wb, limit=240):
    """Excel 公式內字串常值不得超過 255 字元（外部稽核 2026-11-25）：超過者拆段用 & 串接（每段 ≤ limit）。"""
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and '"' in v:
                    c.value = _split_formula(v, limit)

def _split_formula(f, limit):
    out = []; i = 0; n = len(f)
    while i < n:
        ch = f[i]
        if ch != '"':
            out.append(ch); i += 1; continue
        j = i + 1; buf = []
        while j < n:
            if f[j] == '"':
                if j + 1 < n and f[j + 1] == '"': buf.append('""'); j += 2; continue
                break
            buf.append(f[j]); j += 1
        lit = "".join(buf)
        if len(lit) <= limit:
            out.append('"' + lit + '"')
        else:
            parts = []; cur = ""
            for tok in re.findall(r'""|.', lit, flags=re.S):
                if len(cur) + len(tok) > limit: parts.append(cur); cur = ""
                cur += tok
            if cur: parts.append(cur)
            out.append("(" + "&".join('"' + p + '"' for p in parts) + ")")
        i = j + 1
    return "".join(out)

# ====================================================================== 情境頁
def scenario(wb, ws, sc):
    """寫一個情境（sc＝A／B／C）的完整損益、現金流、DCF。回傳 {key: 列}。"""
    ws["A1"] = f"{ws.title} — 情境 {sc}（{ {'A':'樂觀','B':'基準','C':'保守'}[sc] }）：命題模組（原型 P）→ 營收線 → 損益表 → 現金流 → DCF（US$M，會計年度＝曆年）"
    ws["A2"] = "FY2024A–FY2025A＝實績（Hist 頁）；FY2026＝前九個月實績（Hist 頁）加第四季預測（E 欄；第四季單獨列於「FY2026 第四季」區）；FY2027E–FY2032E＝預測。分化只在 AI 相關驅動（代理身分、模組加購、價格侵蝕、分析次數）；單位數成長與 Product 路徑三情境相同。"
    spec = []
    def R(key, label, unit="US$M", h=None, f=None, fmt="#,##0.0", note="", bold=False):
        spec.append(dict(key=key, label=label, unit=unit, h=h, f=f, fmt=fmt, note=note, bold=bold))
    def HD(t): spec.append(dict(key=None, label=t, hdr=True))
    HD("年度")
    R("yr", "會計年度（FY＝曆年，年底 12 月 31 日）", "年", [2024, 2025, 2026], None, "0")
    R("tt", "距 FY2026 年數", "年", ["=[yr]-2026"] * 3, "=[yr]-2026", "0")
    HD("一、營收分部（官方營收線：Product 與 Service；Service 再分 Security subscription、Technical support and other）")
    R("prod", "Product", "US$M", ["=h_prod_24", "=h_prod_25", "=h_n26_prod+[q4p]"], "=[prod-1]*(1+gp_27+(gp_32-gp_27)*([yr]-2027)/5)*(1-IF([yr]=2028,tail_dist,0))", "#,##0.0", "Product（硬體與授權）：FY2026＝前九個月實績＋第四季預測；之後以成長路徑驅動（Analogy／Assumed）；FY2028 含經銷商流失尾端風險（基準 0）")
    R("svc", "Service", "US$M", ["=h_svc_24", "=h_svc_25", "=h_n26_svc+[q4s]"], "=[U]*[Rper]", "#,##0.0", "Service＝Security subscription＋Technical support and other；預測＝受保護單位 × 每單位營收（命題模組）")
    R("secsub", "Security subscription", "US$M", ["=h_secsub_24", "=h_secsub_25", "=[svc]*h_n26_secsub/h_n26_svc"], "=[svc]*$E[secsub]/$E[svc]", "#,##0.0", "FY2026 起依前九個月占比拆分，只作 10-K 子列展示")
    R("tsup", "Technical support and other", "US$M", ["=h_tsup_24", "=h_tsup_25", "=[svc]-[secsub]"], "=[svc]-[secsub]", "#,##0.0")
    R("rev", "合併營收", "US$M", ["=h_rev_24", "=h_rev_25", "=[prod]+[svc]"], "=[prod]+[svc]", "#,##0.0", bold=True)
    R("chk1", "檢查：Product＋Service－合併營收", "US$M", ["=[prod]+[svc]-[rev]"] * 3, "=[prod]+[svc]-[rev]", "0.0")
    R("chk3", "檢查：Security subscription＋Technical support and other－Service", "US$M", ["=[secsub]+[tsup]-[svc]"] * 3, "=[secsub]+[tsup]-[svc]", "0.0")
    HD("FY2026 第四季（預測；2026-10-01 至 12-31；前三季為實績，已含於上列 FY2026 欄）")
    R("q4p", "第四季 Product（對 2025 年第四季 × (1＋年增)）", "US$M", [None, None, "=h_q425_prod*(1+gq_4)"], None, "#,##0.0", "年增 gq_4（Assumed）")
    R("q4s", "第四季 Service（對 2025 年第四季 × (1＋單位數年增)）", "US$M", [None, None, "=h_q425_svc*(1+gu_26)"], None, "#,##0.0", "每單位營收 FY2026 起點不變，故 Service 年增＝單位數年增 gu_26")
    R("q4rev", "第四季合併營收", "US$M", [None, None, "=[q4p]+[q4s]"], None, "#,##0.0", bold=True)
    R("q4ng", "第四季 Non-GAAP 營業利益（營收 × 核心率 nm_0）", "US$M", [None, None, "=[q4rev]*nm_0"], None, "#,##0.0")
    R("q4sbc", "第四季 SBC（營收 × sbc_pct）", "US$M", [None, None, "=[q4rev]*sbc_pct"], None, "#,##0.0")
    R("q4am", "第四季收購無形資產攤銷（年化÷4，受剩餘餘額限制）", "US$M", [None, None, "=MIN(amort_run/4,h_n26_intang)"], None, "#,##0.0")
    R("q4ebit", "第四季 GAAP EBIT", "US$M", [None, None, "=[q4ng]-[q4sbc]-[q4am]"], None, "#,##0.0")
    R("q4oth", "第四季其他收入（現金與投資收益率 ÷ 4）", "US$M", [None, None, "=ysd*cash_0/4"], None, "#,##0.0")
    R("q4ni", "第四季稅後淨利（GAAP）", "US$M", [None, None, "=([q4ebit]+[q4oth])*(1-tax)"], None, "#,##0.0")
    R("q4da", "第四季折舊與攤銷", "US$M", [None, None, "=dep_pct*[q4rev]+[q4am]"], None, "#,##0.0")
    R("q4cx", "第四季資本支出", "US$M", [None, None, "=cx_pct*[q4rev]"], None, "#,##0.0")
    R("q4nwc", "第四季營運資金淨流入（營收年增量 × nwc_r）", "US$M", [None, None, "=nwc_r*([q4rev]-h_q425_rev)"], None, "#,##0.0")
    R("q4fcf", "第四季自由現金流（淨利＋SBC＋折舊攤銷＋營運資金−資本支出）", "US$M", [None, None, "=[q4ni]+[q4sbc]+[q4da]+[q4nwc]-[q4cx]"], None, "#,##0.0")
    R("q4fcff", "第四季 FCFF（stub：評價日 2026-09-30 之後的現金流）", "US$M", [None, None, "=[q4ebit]*(1-tax_dcf)+[q4da]-[q4cx]+[q4nwc]"], None, "#,##0.0", bold=True)
    HD("二、命題模組 P：按防護範圍計價（Service 營收 ＝ 受保護單位 × 每單位營收）")
    R("nn", "受保護代理身分數（每 1 個 AI 前單位）", "個", [None, None, "=P_n26"], "=P_n26+(P_n32_%s-P_n26)*[tt]/6" % sc, "0.000")
    R("mm", "模組加購 ÷ R0", "%", [None, None, "=P_m26"], "=P_m26+(P_m32_%s-P_m26)*[tt]/6" % sc, "0.0%")
    R("ee", "AI 原生競爭價格侵蝕", "%", [None, None, "=P_e26"], "=P_e26+(P_e32_%s-P_e26)*[tt]/6" % sc, "0.0%")
    R("kk", "AI 資安分析次數（每單位每年）", "次/年", [None, None, "=P_k26"], "=P_k26+(P_k32_%s-P_k26)*[tt]/6" % sc, "#,##0.0")
    R("R0", "AI 前單位營收 R0（＝模組數 × 每模組單價）", "US$", [None, None, "=P_mod*P_px"], "=P_mod*P_px", "#,##0.00")
    R("Rper", "每單位營收（R0 × (1 − 侵蝕 ＋ 加購 ＋ 代理身分數 × 代理單價比)）", "US$", [None, None, "=[R0]*(1-[ee]+[mm]+[nn]*P_rho)"], "=[R0]*(1-[ee]+[mm]+[nn]*P_rho)", "#,##0.00")
    R("gu", "受保護單位數年增", "%", [None, None, "=gu_26"], "=gu_26+(gu_32-gu_26)*([yr]-2026)/6", "0.0%")
    R("U", "受保護單位數（百萬；由 FY2026 Service 營收與 Assumed 每單位營收反推）", "百萬", [None, None, "=[svc]/[Rper]"], "=[U-1]*(1+[gu])*(1-IF([yr]=2028,tail_dist,0))", "#,##0.0", "絕對值依賴 Assumed 的 R0，只用比例；公司不揭露受保護單位數")
    R("chk4", "檢查：FY2026 受保護單位 × 每單位營收 − Service 營收", "US$M", [None, None, "=[U]*[Rper]-[svc]"], None, "0.000")
    R("cps", "每次成功分析推論成本（市場價；含工作負載係數與年路徑）", "US$/次", [None, None, "=tk_cps*ovh"], "=tk_cps*ovh*((1+g_px)*(1+g_tok))^[tt]", "0.0000", "只讀 Tokenomics 快照（TK 頁）")
    R("incr_u", "每單位 AI 營收增量（相對 FY2026）", "US$", [None, None, "=0"], "=[R0]*(([nn]-$E[nn])*P_rho+([mm]-$E[mm]))", "#,##0.0000")
    R("eros_u", "每單位定價侵蝕（相對 FY2026）", "US$", [None, None, "=0"], "=[R0]*([ee]-$E[ee])", "#,##0.0000")
    R("dinf_u", "每單位推論成本增量（相對 FY2026）", "US$", [None, None, "=0"], "=[kk]*[cps]-$E[kk]*$E[cps]", "#,##0.0000")
    R("incr", "AI 營收增量（代理身分＋模組加購；相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[incr_u]", "#,##0.0")
    R("eros", "定價侵蝕（相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[eros_u]", "#,##0.0")
    R("dinf", "推論成本增量（市場價；相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[dinf_u]", "#,##0.0")
    R("ainet", "AI 淨效果（增量 − 侵蝕 − 推論成本；營收口徑，未計入目標價影響）", "US$M", [None, None, "=0"], "=[incr]-[eros]-[dinf]", "#,##0.0", bold=True)
    R("infsh", "推論成本增量 ÷ 營業成本", "%", None, None, "0.000%")
    R("infsh2", "推論成本增量（全成本對照，模型商自做的下限）÷ 營業成本", "%", None, None, "0.000%", "以任務成本比例縮放，不另估 token 價格")
    R("be", "損益兩平所需代理身分單價 ÷ AI 前單價（反解）", "x", None, '=IF([nn]-$E[nn]<=0,"",(([eros_u]+[dinf_u])/[R0]-([mm]-$E[mm]))/([nn]-$E[nn]))', "0.000", "淨效果＝0 時的 P_rho；負值＝不需代理身分收入即為正")
    HD("三、損益鏈（Non-GAAP → GAAP）")
    R("nmeff", "核心 Non-GAAP 營業利益率（最近四季起點＋每年改善）", "%", None, "=nm_0+nm_up*[tt]", "0.0%")
    R("ngcost", "Non-GAAP 營業成本與費用（(1 − 核心率) × (營收＋定價侵蝕) ＋ 推論成本增量）", "US$M", None, "=(1-[nmeff])*([rev]+[eros])+[dinf]", "#,##0.0", "價格侵蝕不減成本")
    R("ngebit", "Non-GAAP 營業利益", "US$M", ["=h_ngebit_24", "=h_ngebit_25", "=h_n26_ngebit+[q4ng]"], "=[rev]-[ngcost]", "#,##0.0", bold=True)
    R("ngm", "Non-GAAP 營業利益率", "%", ["=[ngebit]/[rev]"] * 3, "=[ngebit]/[rev]", "0.0%")
    R("sbcx", "股票薪酬（SBC，non-GAAP 調節項）", "US$M", ["=h_sbc_24", "=h_sbc_25", "=h_n26_sbc+[q4sbc]"], "=[rev]*MAX(0,sbc_pct-sbc_dn*[tt])", "#,##0.0")
    R("bal", "收購無形資產餘額（年底）", "US$M", ["=h_intang_24", "=h_intang_25", "=h_n26_intang-[q4am]"], "=[bal-1]-[amortx]", "#,##0.0")
    R("amortx", "收購無形資產攤銷", "US$M", ["=h_amort_24", "=h_amort_25", None], "=MIN(amort_run,[bal-1])", "#,##0.0", "FY2026 全年欄空白：前九個月逐項攤銷未取得（見 README「未找到」），GAAP EBIT 直接取實績")
    R("litx", "訴訟相關費用", "US$M", ["=h_lit_24", "=h_lit_25", None], "=0", "#,##0.0")
    R("ipgx", "智慧財產權事項利益（營業費用內的收益）", "US$M", ["=h_ipg_24", "=h_ipg_25", None], "=0", "#,##0.0", "預測不計")
    R("ebitg", "GAAP EBIT（Non-GAAP 營業利益 − 股票薪酬 − 攤銷 − 訴訟＋智慧財產權利益）", "US$M", ["=[ngebit]-[sbcx]-[amortx]-[litx]+[ipgx]", "=[ngebit]-[sbcx]-[amortx]-[litx]+[ipgx]", "=h_n26_ebit+[q4ebit]"], "=[ngebit]-[sbcx]-[amortx]-[litx]+[ipgx]", "#,##0.0", "FY2026＝前九個月實績 GAAP 營業利益＋第四季預測")
    R("chk5", "檢查：GAAP EBIT 調節－公司揭露 GAAP 營業利益", "US$M", ["=[ebitg]-h_ebit_24", "=[ebitg]-h_ebit_25", None], None, "0.0")
    R("othx", "其他收入（淨額）", "US$M", ["=h_oth_24", "=h_oth_25", "=h_n26_oth+[q4oth]"], "=ysd*[cash-1]", "#,##0.0", "FY2026＝前九個月實績（含利息、其他收支與權益法損益）＋第四季淨利息收益（預測）；預測＝收益率 × 期初現金與投資；其他收支與權益法損益不預測")
    R("ptix", "稅前利益", "US$M", ["=h_pti_24", "=h_pti_25", "=[ebitg]+[othx]"], "=[ebitg]+[othx]", "#,##0.0")
    R("taxx", "所得稅", "US$M", ["=h_tax_24", "=h_tax_25", "=h_n26_tax+tax*([q4ebit]+[q4oth])"], "=tax*[ptix]", "#,##0.0", "FY2026＝前九個月實績稅額＋第四季（有效稅率 tax × 稅前利益）")
    R("nix", "稅後淨利（GAAP）", "US$M", ["=h_ni_24", "=h_ni_25", "=[ptix]-[taxx]"], "=[ptix]-[taxx]", "#,##0.0", bold=True)
    R("pxb", "買回價（現價以 ke 推算）", "US$", None, "=px*(1+ke)^[tt]", "#,##0.00")
    R("shend", "稀釋股數（期末水準）", "百萬股", [None, None, "=sh_q*(1+dil/4)-bb/4/px"], "=[shend-1]*(1+dil)-bb/[pxb]", "#,##0.0")
    R("shavg", "稀釋加權股數", "百萬股", ["=h_shdil_24", "=h_shdil_25", "=(3*h_n26_shdil+sh_q)/4"], "=([shend-1]+[shend])/2", "#,##0.0", "FY2026＝前三季實績加權平均與第四季起點的平均")
    R("epsx", "GAAP 稀釋 EPS", "US$", ["=h_eps_24", "=h_eps_25", "=[nix]/[shavg]"], "=[nix]/[shavg]", "0.00")
    R("ngni", "Non-GAAP 淨利（(Non-GAAP 營業利益＋其他收入) × (1 − 稅率)）", "US$M", ["=h_ngni_24", "=h_ngni_25", "=([ngebit]+[othx])*(1-tax)"], "=([ngebit]+[othx])*(1-tax)", "#,##0.0", "FY2026 為公式推算（非公司揭露）")
    R("ngeps", "Non-GAAP 稀釋 EPS", "US$", ["=h_ngeps_24", "=h_ngeps_25", "=[ngni]/[shavg]"], "=[ngni]/[shavg]", "0.00", bold=True)
    HD("四、現金流（公司 FCF 定義：營業現金流 − 資本支出；SBC 不扣）")
    R("dax", "折舊與攤銷", "US$M", ["=h_da_24", "=h_da_25", "=h_n26_da+[q4da]"], "=dep_pct*[rev]+[amortx]", "#,##0.0")
    R("cxx", "資本支出", "US$M", ["=h_cx_24", "=h_cx_25", "=h_n26_cx+[q4cx]"], "=cx_pct*[rev]", "#,##0.0")
    R("nwc", "營運資金淨流入（含遞延收入）", "US$M", None, "=nwc_r*([rev]-[rev-1])", "#,##0.0", "FY2026 欄空白：前九個月實績已含於營業現金流")
    R("cfo", "營業活動現金流（淨利＋SBC＋折舊攤銷＋營運資金淨流入）", "US$M", ["=h_ocf_24", "=h_ocf_25", "=h_n26_ocf+[q4ni]+[q4sbc]+[q4da]+[q4nwc]"], "=[nix]+[sbcx]+[dax]+[nwc]", "#,##0.0")
    R("fcf", "自由現金流（扣股利前；本公司無股利）", "US$M", ["=h_fcf_24", "=h_fcf_25", "=[cfo]-[cxx]"], "=[cfo]-[cxx]", "#,##0.0", "FY2024–FY2025 取公司定義（OCF − 資本支出 − IP 事項收入）；FY2026 起 OCF − 資本支出", bold=True)
    R("fcfm", "自由現金流率", "%", ["=[fcf]/[rev]"] * 3, "=[fcf]/[rev]", "0.0%")
    R("cash", "現金與投資（年底；扣買回）", "US$M", ["=h_cashinv_24", "=h_cashinv_25", "=cash_0+[q4fcf]-bb/4"], "=[cash-1]+[fcf]-bb", "#,##0.0")
    HD("五、FCFF DCF（標準規格：NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；年度現金流期中折現、永續價值年底折現；評價日 2026-09-30，FY2026 欄只計第四季 stub）")
    R("nopat", "NOPAT（GAAP EBIT × (1 − DCF 現金稅率)；股票薪酬不加回；FY2026 欄＝第四季）", "US$M", None, "=[ebitg]*(1-tax_dcf)", "#,##0.0")
    spec[-1]["e"] = "=[q4ebit]*(1-tax_dcf)"
    R("fcff", "FCFF（無槓桿自由現金流；FY2026 欄＝第四季）", "US$M", None, "=[nopat]+[dax]-[cxx]+[nwc]", "#,##0.0", bold=True)
    spec[-1]["e"] = "=[q4fcff]"
    R("dfm", "期中折現因子（自評價日起）", "x", None, "=1/(1+wacc)^((DATE(2026,12,31)-val_date)/365+[yr]-2026-0.5)", "0.0000")
    spec[-1]["e"] = "=1/(1+wacc)^(0.5*(DATE(2026,12,31)-val_date)/365)"
    R("pv", "FCFF 現值", "US$M", None, "=[fcff]*[dfm]", "#,##0.0")
    spec[-1]["e"] = "=[fcff]*[dfm]"
    R("fcffs", "FCFF（股票薪酬加回；只作對照）", "US$M", None, "=[fcff]+[sbcx]", "#,##0.0")
    spec[-1]["e"] = "=[fcff]+[q4sbc]"
    R("pvs", "FCFF 現值（股票薪酬加回；只作對照）", "US$M", None, "=[fcffs]*[dfm]", "#,##0.0")
    spec[-1]["e"] = "=[fcffs]*[dfm]"
    rows = {}; r = 4
    for s in spec:
        if s.get("hdr"): r += 1; s["row"] = r; r += 1; continue
        s["row"] = r; rows[s["key"]] = r; r += 1
    scal_start = r + 1
    sc_rows = {}
    scal = [
        ("ebitn", "終端年 EBIT（FY2032 Non-GAAP 營業利益 − 股票薪酬；排除收購無形資產攤銷）", "US$M", "=K{ngebit}-K{sbcx}"),
        ("nopat33", "終端年 NOPAT（FY2033＝終端年 EBIT × (1＋g) × (1 − 稅率)）", "US$M", "=C{ebitn}*(1+g)*(1-tax_dcf)"),
        ("ronic", "RONIC（預設＝WACC）", "%", "=wacc+ronic_x"),
        ("tdtv", "終值折現年數（評價日至 FY2032 年底；tv_end＝0 時減 0.5＝前一版期中慣例，基準 tv_end＝1 不減）", "年", "=(DATE(2032,12,31)-val_date)/365-0.5*(1-tv_end)"),
        ("tv", "永續價值（FY2032 年底）", "US$M", "=IF(tv_alt=1,K{fcff}*(1+g)/(wacc-g),C{nopat33}*(1-g/C{ronic})/(wacc-g))"),
        ("pvtv", "永續價值現值（折現年數依 tv_end；基準＝FY2032 年底）", "US$M", "=C{tv}/(1+wacc)^C{tdtv}"),
        ("pvx", "明確期 FCFF 現值合計（FY2026 第四季 stub＋FY2027–FY2032）", "US$M", "=E{pv}+SUM(F{pv}:K{pv})"),
        ("ev", "企業價值 EV", "US$M", "=C{pvx}+C{pvtv}"),
        ("ncash", "淨現金（現金與投資 − 債務本金）", "US$M", "=cash_0-debt"),
        ("eqv", "股權價值", "US$M", "=C{ev}+C{ncash}"),
        ("shv", "評價日股數（流通股＋RSU＋選擇權庫藏股法淨股數＋PSU×計入比例）", "百萬股", "=sh_out+rsu+opt_n*MAX(0,1-opt_k/px)+psu*psu_in"),
        ("vps", "每股價值（評價日 2026-09-30）", "US$", "=C{eqv}/C{shv}"),
        ("roll", "推到目標時點的倍數（ke，自評價日起）", "x", "=(1+ke)^((tp_date-val_date)/365)"),
        ("tpdcf", "DCF 目標價（目標時點；負值取 0）", "US$", "=MAX(0,C{vps}*C{roll})"),
        ("ebitns", "終端年 EBIT（股票薪酬加回；對照）", "US$M", "=C{ebitn}+K{sbcx}"),
        ("nopat33s", "終端年 NOPAT（股票薪酬加回；對照）", "US$M", "=C{ebitns}*(1+g)*(1-tax_dcf)"),
        ("tvs", "永續價值（股票薪酬加回；對照）", "US$M", "=IF(tv_alt=1,K{fcffs}*(1+g)/(wacc-g),C{nopat33s}*(1-g/C{ronic})/(wacc-g))"),
        ("evsb", "企業價值 EV（股票薪酬加回；對照）", "US$M", "=E{pvs}+SUM(F{pvs}:K{pvs})+C{tvs}/(1+wacc)^C{tdtv}"),
        ("vpss", "每股價值（股票薪酬加回；評價日；對照）", "US$", "=(C{evsb}+C{ncash})/C{shv}"),
        ("tpdcfs", "DCF（股票薪酬加回）目標價（目標時點；對照，不進加權目標價）", "US$", "=MAX(0,C{vpss}*C{roll})"),
        ("tvsh", "永續價值占 EV", "%", '=IF(C{ev}>0,C{pvtv}/C{ev},"N/M")'),
        ("ttmt", "目標時點 TTM 營收（FY2026 ＋ 目標日距 FY2026 年底的比例 × FY2027 增量）", "US$M", "=E{rev}+MIN(1,MAX(0,(tp_date-DATE(2026,12,31))/365))*(F{rev}-E{rev})"),
        # v0.3：同業與歷史 P/S 的市值都是「收盤 × 基本流通股數」，所以每股要除以基本股數（目標時點、含模型自己的淨發行與買回），不除以含未歸屬 RSU 的稀釋股數；DCF 仍用稀釋股數
        ("shb", "目標時點基本股數（流通股 × (1＋年淨發行)^持有年數 − 年買回 ÷ 現價 × 持有年數；不含未歸屬 RSU 與選擇權）", "百萬股", "=sh_out*(1+dil)^((tp_date-px_date)/365)-bb/px*(tp_date-px_date)/365"),
        ("tpcmp", "Comparable 目標價（同業中位 P/S × 歷史相對倍數 × 目標時點 TTM 營收 ÷ 目標時點基本股數）", "US$", "=ps_med*rel_use*C{ttmt}/C{shb}"),
        ("tps", "情境目標價（DCF 與 Comparable 依權重）", "US$", "=w_dcf*C{tpdcf}+(1-w_dcf)*C{tpcmp}"),
        ("gate", "收支關卡：FY2027–FY2031 自由現金流（扣股利）合計", "US$M", "=SUM(F{fcf}:J{fcf})"),
    ]
    r = scal_start; ws.cell(r - 1, 1, "六、DCF 彙總與目標價").font = BOLD
    for k, lab, u, f in scal:
        sc_rows[k] = r; r += 1
    allrows = dict(rows); allrows.update(sc_rows)
    pat = re.compile(r"\[([a-z0-9_A-Z]+?)(-1)?\]")
    LK = rows
    def conv(t, col, prevcol):
        def sub(m):
            k, prev = m.group(1), m.group(2)
            return f"{prevcol if prev else col}{LK[k]}"
        t = re.sub(r"\$E\[([A-Za-z0-9_]+)\]", lambda m: f"$E${LK[m.group(1)]}", t)
        return pat.sub(sub, t)
    ws["A3"] = "項目"; ws["B3"] = "單位"
    for y in YEARS: ws[f"{COLS[y]}3"] = f"FY{y}{'A' if y <= 2025 else 'E'}"
    ws["L3"] = "說明"
    for c in "ABCDEFGHIJKL": ws[f"{c}3"].font = BOLD
    for s in spec:
        if s.get("hdr"):
            ws.cell(s["row"], 1, s["label"]).font = BOLD; continue
        r = s["row"]; ws.cell(r, 1, s["label"]); ws.cell(r, 2, s["unit"])
        if s["bold"]: ws.cell(r, 1).font = BOLD
        for i, y in enumerate(YEARS):
            col = COLS[y]; prevcol = CL(2 + i)
            if s["key"] == "yr": v = y
            elif y == 2026 and s.get("e"): v = s["e"]
            elif y <= 2026:
                h = s["h"]; v = h[i] if h else None
            else:
                v = s["f"]
            if isinstance(v, str): v = conv(v, col, prevcol)
            if v is None: continue
            c = ws[f"{col}{r}"]; c.value = v; c.number_format = s["fmt"]
        if s["note"]: ws.cell(r, 12, s["note"])
    for k, lab, u, f in scal:
        r = sc_rows[k]; ws.cell(r, 1, lab); ws.cell(r, 2, u)
        ff = f.format(**allrows)
        c = ws.cell(r, 3, ff); c.number_format = "#,##0.00" if u in ("US$", "x", "年") else ("0.0%" if u == "%" else "#,##0.0")
    ws.column_dimensions["A"].width = 78; ws.column_dimensions["B"].width = 9; ws.column_dimensions["L"].width = 70
    for y in YEARS: ws.column_dimensions[COLS[y]].width = 11
    # 標準損益表
    r = max(sc_rows.values()) + 2
    ws.cell(r, 1, "標準損益表（GAAP；US$M，EPS 為 US$）——由上方各列引用").font = BOLD; r += 1
    std = {}
    LK = dict(rows)
    ws.cell(r, 1, "標準損益表年度"); std["hdr"] = r
    for y in YEARS: ws[f"{COLS[y]}{r}"] = f"FY{y}{'A' if y <= 2025 else 'E'}"
    r += 1
    def srow(key, label, f_hist, fmt="#,##0.0", unit="US$M"):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit); std[key] = r
        for i, y in enumerate(YEARS):
            col = COLS[y]; prevcol = CL(2 + i)
            t = f_hist
            if t is None: continue
            ws[f"{col}{r}"] = conv(t, col, prevcol) if "[" in t else t
            ws[f"{col}{r}"].number_format = fmt
        LK[key] = r
        r += 1
    srow("rev", "營收", "=[rev]")
    srow("yoy", "營收年增率", "=[rev]/[rev-1]-1", fmt="0.0%", unit="%")
    ws[f"C{std['yoy']}"] = "=C%d/h_rev_23-1" % std["rev"]; ws[f"C{std['yoy']}"].number_format = "0.0%"
    srow("cogs", "營業成本", None)
    srow("gp", "毛利", None)
    srow("gm", "毛利率", "=[gp]/[rev]", fmt="0.0%", unit="%")
    srow("opex", "營業費用", None)
    srow("oi", "營業利益", "=[ebitg]")
    srow("om", "營業利益率", "=[oi]/[rev]", fmt="0.0%", unit="%")
    srow("oth", "其他收入（淨額）", "=[othx]")
    srow("pti", "稅前利益", "=[ptix]")
    srow("tax", "所得稅", "=[taxx]")
    srow("ni", "稅後淨利", "=[nix]")
    srow("nm", "淨利率", "=[ni]/[rev]", fmt="0.0%", unit="%")
    srow("eps", "EPS（完全稀釋，GAAP）", "=[epsx]", fmt="0.00", unit="US$")
    ws.cell(r, 1, "比率區").font = BOLD; std["ratio"] = r; r += 1
    for j, (k, lab) in enumerate((("r_yoy", "營收年增率（比率區）"), ("r_gm", "毛利率（比率區）"), ("r_om", "營業利益率（比率區）"), ("r_nm", "淨利率（比率區）"), ("r_niy", "淨利年增率"))):
        ws.cell(r + j, 1, lab); ws.cell(r + j, 2, "%"); std[k] = r + j
    for i, y in enumerate(YEARS):
        col = COLS[y]; prevcol = CL(2 + i)
        ws[f"{col}{r}"] = f"={col}{std['yoy']}"; ws[f"{col}{r+1}"] = f"={col}{std['gm']}"; ws[f"{col}{r+2}"] = f"={col}{std['om']}"; ws[f"{col}{r+3}"] = f"={col}{std['nm']}"
        if i > 0: ws[f"{col}{r+4}"] = f'=IF({prevcol}{std["ni"]}>0,{col}{std["ni"]}/{prevcol}{std["ni"]}-1,"N/M")'
        for k in range(5): ws[f"{col}{r+k}"].number_format = "0.0%"
    r += 6
    ws.cell(r, 1, "標準損益表說明：GAAP 口徑（財報法定口徑，便於對 10-K）；公司與市場主要使用 non-GAAP（上方「三、損益鏈」與 Non-GAAP EPS 列）。FY2026 欄：營業成本與營業費用＝前九個月實績＋第四季（FY2025 營業成本占總成本比 ×（第四季營收 − 第四季 GAAP EBIT））；預測期營業成本＝同比 ×（營收 − GAAP EBIT），營業費用為其餘（Assumed 切分，不影響營業利益）。").alignment = Alignment(wrap_text=False)
    std["note"] = r
    for i, y in enumerate(YEARS):
        col = COLS[y]
        if y <= 2025:
            ws[f"{col}{std['cogs']}"] = f"=h_cogs_{str(y)[2:]}"; ws[f"{col}{std['opex']}"] = f"=h_opex_{str(y)[2:]}"
        elif y == 2026:
            ws[f"{col}{std['cogs']}"] = f"=h_n26_cogs+cogs_sh*({col}{rows['q4rev']}-{col}{rows['q4ebit']})"; ws[f"{col}{std['opex']}"] = f"=({col}{rows['rev']}-{col}{rows['ebitg']})-{col}{std['cogs']}"
        else:
            ws[f"{col}{std['cogs']}"] = f"=cogs_sh*({col}{rows['rev']}-{col}{rows['ebitg']})"; ws[f"{col}{std['opex']}"] = f"=({col}{rows['rev']}-{col}{rows['ebitg']})-{col}{std['cogs']}"
        ws[f"{col}{std['gp']}"] = f"={col}{std['rev']}-{col}{std['cogs']}"
        for k in ("cogs", "opex", "gp"): ws[f"{col}{std[k]}"].number_format = "#,##0.0"
    ws.cell(r + 1, 1, "檢查：標準損益表 營業利益 − (毛利 − 營業費用)")
    for i, y in enumerate(YEARS):
        col = COLS[y]; ws[f"{col}{r+1}"] = f"={col}{std['oi']}-({col}{std['gp']}-{col}{std['opex']})"; ws[f"{col}{r+1}"].number_format = "0.0"
    std["chk"] = r + 1
    for y in YEARS:
        if y >= 2027:
            col = COLS[y]
            ws[f"{col}{rows['infsh']}"] = f"={col}{rows['dinf']}/{col}{std['cogs']}"
            ws[f"{col}{rows['infsh2']}"] = f"={col}{rows['dinf']}*TK!$C$12/TK!$C$11/{col}{std['cogs']}"
    rows.update(sc_rows); rows.update({"std_" + k: v for k, v in std.items()})
    return rows

# ====================================================================== 估值頁
def tier_f(u):
    return f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'

def valuation(wb, S, RW):
    ws = S["Val"]; R = RW["PL"]
    ws["A1"] = "Val — 估值：DCF（FCFF）與同業 P/S（Comparable）加權；三情境各算一次再依權重加權"
    rows = {}
    def put(key, label, b=None, c=None, d=None, fmt="#,##0.00", note="", bold=False):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, label).font = BOLD if bold else Font()
        for col, v in zip((2, 3, 4), (b, c, d)):
            if v is not None:
                cc = ws.cell(r, col, v); cc.number_format = fmt
        if note: ws.cell(r, 5, note)
        return r
    put.r = 3
    ws.cell(2, 1, "項目").font = BOLD; ws.cell(2, 2, "值／情境 A").font = BOLD; ws.cell(2, 3, "情境 B").font = BOLD; ws.cell(2, 4, "情境 C").font = BOLD
    put("sec1", "折現率（WACC，CAPM）", bold=True)
    put("rf", "無風險利率", "=rf", fmt="0.00%")
    put("beta", "β（Blume 調整後）", "=beta", fmt="0.000")
    put("erp", "股權風險溢酬", "=erp", fmt="0.00%")
    put("ke", "股權成本 ke＝rf＋β×ERP", "=B{rf}+B{beta}*B{erp}", fmt="0.00%")
    put("kdat", "稅後債務成本", "=kd*(1-tax)", fmt="0.00%")
    put("ew", "股權市值（現價 × 評價日股數）", "=px*(sh_out+rsu)", fmt="#,##0")
    put("dw", "債務（本金）", "=debt", fmt="#,##0")
    put("wacc", "WACC（含 Sens 加減）", "=B{ew}/(B{ew}+B{dw})*B{ke}+B{dw}/(B{ew}+B{dw})*B{kdat}+wacc_adj", fmt="0.00%", bold=True)
    put("gg", "永續成長率 g", "=g", fmt="0.00%")
    put("ronic", "RONIC（預設＝WACC）", "=B{wacc}+ronic_x", fmt="0.00%")
    put("sec2", "目標價與評等（目標時點＝現價日起 12 個月）", bold=True)
    put("px", "現價（" + PXD + " 收盤）", "=px", fmt="#,##0.00")
    put("tp", "加權目標價（DCF 與 Comparable 加權）", "=w_dcf*B{tpdcf}+(1-w_dcf)*B{tpcmp}", bold=True)
    put("tpdcf", "DCF 目標價（三情境加權）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpdcf"],) * 3))
    put("tpcmp", "Comparable 目標價（同業 P/S 法，三情境加權）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpcmp"],) * 3))
    put("cons", "市場共識目標價（賣方 43 家平均，頁面基準日 2026-11-25）", "=cons_tp", note="顯示用，只作對照，不進模型")
    put("up", "加權目標價上檔空間", "=B{tp}/B{px}-1", fmt="+0.0%;-0.0%")
    put("upd", "DCF 目標價上檔空間", "=B{tpdcf}/B{px}-1", fmt="+0.0%;-0.0%")
    put("upc", "Comparable 目標價上檔空間", "=B{tpcmp}/B{px}-1", fmt="+0.0%;-0.0%")
    put("tier", "級距（> +50%、> +25%、≥ −25%、≥ −50%）", '=' + tier_f("B{up}"))
    put("vrate", "估值評等（只看上檔空間）", '=' + tier_f("B{up}"), bold=True)
    put("gate", "入不敷出判定用（收支關卡：FY2027–FY2031 自由現金流扣股利合計，情境 B）", "=PL!C%d" % R["gate"], fmt="#,##0")
    put("gatev", "收支關卡 A／B／C（FY2027–FY2031 自由現金流扣股利合計，US$M）", "=PL_A!C%d" % R["gate"], "=PL!C%d" % R["gate"], "=PL_C!C%d" % R["gate"], fmt="#,##0")
    put("gtxt", "入不敷出判定", '=IF(B{gate}<0,"不通過","通過")')
    put("rec", "投資建議", '=IF(AND(B{gate}<0,OR(B{vrate}="強力買進",B{vrate}="買進")),"收支不足",B{vrate})', bold=True)
    put("scn", "情境目標價 A／B／C", "=PL_A!C%d" % R["tps"], "=PL!C%d" % R["tps"], "=PL_C!C%d" % R["tps"])
    put("scndcf", "情境 DCF 目標價 A／B／C", "=PL_A!C%d" % R["tpdcf"], "=PL!C%d" % R["tpdcf"], "=PL_C!C%d" % R["tpdcf"])
    put("scncmp", "情境 Comparable 目標價 A／B／C", "=PL_A!C%d" % R["tpcmp"], "=PL!C%d" % R["tpcmp"], "=PL_C!C%d" % R["tpcmp"])
    put("tpsb", "DCF（股票薪酬加回）目標價（三情境加權；只作對照，不進加權目標價）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpdcfs"],) * 3), note="股票薪酬當非現金費用加回，股數未計未來發行，數字偏高")
    put("scnsb", "情境 DCF（股票薪酬加回）目標價 A／B／C", "=PL_A!C%d" % R["tpdcfs"], "=PL!C%d" % R["tpdcfs"], "=PL_C!C%d" % R["tpdcfs"])
    put("vpsb", "情境 DCF（股票薪酬加回）每股價值 A／B／C（評價日）", "=PL_A!C%d" % R["vpss"], "=PL!C%d" % R["vpss"], "=PL_C!C%d" % R["vpss"])
    put("scnw", "情境權重 A／B／C", "=tp_wA", "=tp_wB", "=tp_wC", fmt="0%")
    put("sec3", "DCF 彙總（情境 A／B／C；US$M）", bold=True)
    for k, lab, u in [("pvx", "明確期 FCFF 現值（含 FY2026 第四季 stub）", "#,##0"), ("pvtv", "永續價值現值", "#,##0"), ("ev", "企業價值 EV", "#,##0"), ("ncash", "淨現金", "#,##0"), ("eqv", "股權價值", "#,##0"),
                      ("shv", "評價日股數（百萬）", "#,##0.0"), ("vps", "每股價值（評價日）", "#,##0.00"), ("tpdcf", "DCF 目標價", "#,##0.00"), ("tvsh", "永續價值占 EV", "0.0%")]:
        put("d_" + k, lab, "=PL_A!C%d" % R[k], "=PL!C%d" % R[k], "=PL_C!C%d" % R[k], fmt=u)
    put("sec4", "同業 P/S（Comparable 主腿；與歷史相對倍數同口徑；同業 3 家：PANW、CHKP、CRWD；Zscaler 已宣布被併購，剔除；價格日 " + PSDATES["PANW"] + " 至 " + max(PSDATES.values()) + "，見各列）", bold=True)
    put("psf", "對照：Fortinet 現價 P/S（現價 × 流通股 ÷ 最近四季營收；不進同業中位）", "=px*sh_out/h_ttm_rev", fmt="0.00")
    put("psp", "同業 P/S：Palo Alto Networks（價格日 " + PSDATES["PANW"] + "）", "=ps_pa", fmt="0.00")
    put("psc", "同業 P/S：Check Point（價格日 " + PSDATES["CHKP"] + "）", "=ps_c", fmt="0.00")
    put("pscr", "同業 P/S：CrowdStrike（價格日 " + PSDATES["CRWD"] + "）", "=ps_cr", fmt="0.00")
    put("psmed", "同業中位 P/S（3 家；不做迴歸）", "=IF(peer_alt=1,RelHist!$B$%d,MEDIAN(B{psp}:B{pscr}))" % ALTROW["keep"], fmt="0.00", bold=True, note="In 頁 peer_alt＝1 時改用含 Zscaler 的 4 家中位（只供敏感度）")
    put("psz", "對照：Zscaler P/S，最新收盤／公告前股價（併購標的，不進中位）", "=ps_z", "=ps_z*zs_un/%s" % PSROW["ZS"]["收盤價"], fmt="0.00", note="公告前股價見 In 頁 zs_un；同一股數與近四季營收")
    put("adj", "歷史相對倍數（geo_base；PS 與 PSG 兩讀數幾何平均）", "=IF(peer_alt=1,RelHist!$C$%d,MIN(MAX(rel_adj,rel_pmin),rel_pmax))" % ALTROW["keep"], fmt="0.00", note="夾在本公司近 20 季相對 P/S 最低到最高之間（規格第 5 節第 3 條；基準未觸界）。共用庫 relmult_hist（RelHist 頁；Derived）；主腿用 P/S 是為與 PS／PSG 相對值同口徑，避免重複計入利潤率差")
    put("ttm", "目標時點 TTM 營收（A／B／C；US$M）", "=PL_A!C%d" % R["ttmt"], "=PL!C%d" % R["ttmt"], "=PL_C!C%d" % R["ttmt"], fmt="#,##0")
    put("cmp", "Comparable 目標價（A／B／C）", "=PL_A!C%d" % R["tpcmp"], "=PL!C%d" % R["tpcmp"], "=PL_C!C%d" % R["tpcmp"])
    put("sec4a", "評等對同業組合的敏感度（各組合自己重算歷史相對倍數；只作對照，不進加權目標價）", bold=True)
    wt = "(tp_wA*B{ttm}+tp_wB*C{ttm}+tp_wC*D{ttm})/PL!C%d" % R["shb"]
    def altrow(a):
        q = ALTROW[a["key"]]
        put("alt_" + a["key"], "同業處理：" + a["label"] + "：加權目標價", f"=w_dcf*B{{tpdcf}}+(1-w_dcf)*RelHist!$B${q}*RelHist!$C${q}*" + wt, note=f'="同業中位 P/S "&TEXT(RelHist!$B${q},"0.00")&" × 係數 "&TEXT(RelHist!$C${q},"0.00")&"；同業比較 "&TEXT(RelHist!$B${q}*RelHist!$C${q}*' + wt + ',"0.00")&"；上檔 "&TEXT(B{alt_' + a["key"] + '}/B{px}-1,"+0.0%;-0.0%")&"，"&' + tier_f("(B{alt_" + a["key"] + "}/B{px}-1)"))
    for a in ALT:
        altrow(a)
        if a["key"] in ("keep", "pre"):
            put("altr_" + a["key"], "同業處理：" + a["label"] + "：估值評等", "=" + tier_f("(B{alt_" + a["key"] + "}/B{px}-1)"))
    put("alt_min", "基準與上列各處理的加權目標價：最低", "=MIN(B{tp}," + ",".join("B{alt_" + a["key"] + "}" for a in ALT) + ")")
    put("alt_max", "基準與上列各處理的加權目標價：最高", "=MAX(B{tp}," + ",".join("B{alt_" + a["key"] + "}" for a in ALT) + ")")
    put("alt_now", "相對倍數改用現行值（Fortinet 現價 P/S ÷ 同業中位）：加權目標價", "=w_dcf*B{tpdcf}+(1-w_dcf)*B{psf}*" + wt)
    # Palo Alto 市值已含 CyberArk、近四季營收只含交割後，倍數偏高；中位剛好是它，所以列出補足後的結果（共用同業檔不改）
    put("panwx", "對照：Palo Alto P/S 補足 CyberArk 併入前營收後", "=B{psp}*panw_ttm/(panw_ttm+cya_q*cya_d/92)", fmt="0.00", note="CyberArk 2025 第四季營收按天數（除以 92 天）補進近四季營收；歷史相對倍數沒有重算")
    put("alt_cya", "Palo Alto 營收補足 CyberArk 後：加權目標價", "=w_dcf*B{tpdcf}+(1-w_dcf)*MEDIAN(B{panwx},B{psc},B{pscr})*B{adj}*" + wt)
    put("brk", "中立與放空的分界（上檔 −25%）對應的同業中位 P/S（其餘不動）", "=(0.75*B{px}-w_dcf*B{tpdcf})/(1-w_dcf)/(B{adj}*" + wt + ")", note="＝（0.75 × 現價 − w × DCF）÷（1 − w）÷（係數 × 目標時點 TTM 營收 ÷ 基本股數）")
    put("sec4b", "對照：前瞻本益比 Comparable（不進加權目標價；盈餘型倍數與 PS 相對值口徑不同）", bold=True)
    put("pef", "對照：Fortinet 資料商前瞻本益比（不進同業中位）", "=pe_f", fmt="0.00")
    put("pep", "同業前瞻本益比：Palo Alto Networks", "=pe_p", fmt="0.00")
    put("pec", "同業前瞻本益比：Check Point", "=pe_c", fmt="0.00")
    put("pen", "同業前瞻本益比：CrowdStrike", "=pe_n", fmt="0.00")
    put("pemed", "同業前瞻本益比中位數（3 家；不做迴歸）", "=MEDIAN(B{pep}:B{pen})", fmt="0.00", bold=True)
    put("eps28", "FY2028 Non-GAAP EPS（A／B／C）", "=PL_A!G%d" % R["ngeps"], "=PL!G%d" % R["ngeps"], "=PL_C!G%d" % R["ngeps"])
    put("pxpe", "FTNT 資料商前瞻本益比 ÷ 同業中位數（展示；本公司現行相對值）", "=pe_f/B{pemed}", fmt="0.00", note='="分子為 StockAnalysis 2026-11-13 前瞻本益比（Interested-party，資料商口徑）；逾期 "&' + tdays("DATE(2026,11,13)") + '&" 個交易日，FTNT 股價此後已變動，只作對照"')
    put("pe1", "對照：前瞻本益比目標價，相對值 1.00（A／B／C）", "=B{pemed}*B{eps28}", "=B{pemed}*C{eps28}", "=B{pemed}*D{eps28}", note="不進加權目標價")
    put("pe2", "對照：前瞻本益比目標價，本公司現行相對值（A／B／C）", "=B{pemed}*B{pxpe}*B{eps28}", "=B{pemed}*B{pxpe}*C{eps28}", "=B{pemed}*B{pxpe}*D{eps28}", note="不進加權目標價")
    put("pemod", "FTNT 現價 ÷ 模型 FY2027 Non-GAAP EPS（情境 B；NTM 近似）", "=px/PL!F%d" % R["ngeps"], fmt="0.00")
    put("sec5", "期間與評等邊界", bold=True)
    put("per_d", "折現期間（評價日 → 目標時點，年）", "=(tp_date-val_date)/365", fmt="0.00")
    put("per_h", "持有期間（現價日 → 目標時點，年）", "=(tp_date-px_date)/365", fmt="0.00")
    put("bdist", "加權上檔空間距最近評等邊界（百分點）", "=MIN(ABS(B{up}-0.5),ABS(B{up}-0.25),ABS(B{up}+0.25),ABS(B{up}+0.5))*100", fmt="0.0")
    put("bflag", "距邊界揭露（不到 5 個百分點才顯示）", '=IF(B{bdist}<5,"加權上檔空間距最近評等邊界只差 "&TEXT(B{bdist},"0.0")&" 個百分點","距最近評等邊界 "&TEXT(B{bdist},"0.0")&" 個百分點（未貼近）")&"；單一輸入變動是否翻評等（Sens 整本重算）見下列 (a)–(f) 列"')
    def flip(tag, lab, key, col):
        srow = 12 + [c_[1] for c_ in make_cases()].index(key)   # Sens 案例列（sensitivity() 自第 12 列起依 make_cases 順序）；直接引用單格，避免整欄參照被敏感度覆蓋檢查視為下游
        rng = lambda c: f"Sens!${c}${srow}"
        u = f'({rng(col)}/B{{px}}-1)'
        dc = rng("F" if col == "D" else "G")
        put("flip_" + tag, f"單一變動對評等的影響 {tag}：{lab}",
            f'=IF(ISNUMBER({rng(col)}),"({tag}) {lab}：加權目標價 "&TEXT({rng(col)},"0.00")&"（DCF "&TEXT({dc},"0.0")&"），上檔空間 "&TEXT({u},"+0.0%;-0.0%")&"，評等"&' + tier_f(u) + '&IF(' + tier_f(u) + f'<>B{{vrate}},"，與基準不同（翻評等）","，與基準相同（不翻）"),"({tag}) {lab}：待敏感度結果")')
    flip("a", "終值以最後一年期中折現（前一版慣例；本版基準為最後預測年度年底，工作單 G14 第 2 節第 3 點）", "tv_end", "D" if STEP != "legacy_mid" else "E")
    flip("b", "β 高案（+0.15）", "beta", "E")
    flip("c", "FY2027 Product 年增低案（−10%）", "gp_27", "D")
    flip("e", "同業 P/S 三家都取共用庫最近一季中位（對照）", "ps_db", "D")
    flip("f", "Product 路徑同時取低（第四季年增 12%、FY2027 −10%、FY2032 +1%）", "hw_down", "D")
    put("flip_d", "單一變動對評等的影響 d（反方向）：同業 P/S 價格日",
        '="(d) 同業 P/S 價格日：三家同業與 FTNT 現價同為 "&TEXT(ps_date,"yyyy-mm-dd")&"（與現價日差 "&' + tdays("ps_date") + '&" 個交易日），無價格日錯位；前一版同業價格日 2026-11-24 至 11-27、FTNT 現價 139.48，同業中位 P/S 17.47（4 家，含 Zscaler），本版 3 家 "&TEXT(ps_med,"0.00")&"，Comparable "&TEXT(B{tpcmp},"0.00")&"，加權上檔 "&TEXT(B{up},"+0.0%;-0.0%")&"；前瞻本益比仍逾期（只作對照）"')
    put("attr_d", "上檔空間歸因：DCF 貢獻（w × (DCF − 現價) ÷ 現價）", "=w_dcf*(B{tpdcf}-B{px})/B{px}", fmt="+0.0%;-0.0%")
    put("attr_c1", "上檔空間歸因：Comparable 同業中位倍數貢獻（(1 − w) × (Comparable ÷ 調整係數 − 現價) ÷ 現價）", "=(1-w_dcf)*(B{tpcmp}/rel_use-B{px})/B{px}", fmt="+0.0%;-0.0%")
    put("attr_c2", "上檔空間歸因：歷史相對倍數調整貢獻（(1 − w) × (Comparable − Comparable ÷ 調整係數) ÷ 現價）", "=(1-w_dcf)*(B{tpcmp}-B{tpcmp}/rel_use)/B{px}", fmt="+0.0%;-0.0%", note="三段相加＝加權上檔空間")
    for r in range(3, put.r):
        for col in (2, 3, 4, 5):
            c = ws.cell(r, col)
            if isinstance(c.value, str) and "{" in c.value:
                c.value = re.sub(r"\{(\w+)\}", lambda m: str(rows[m.group(1)]), c.value)
    for k in ("ke", "wacc"): bname(wb, k, f"Val!$B${rows[k]}")
    bname(wb, "pe_med", f"Val!$B${rows['pemed']}"); bname(wb, "ps_med", f"Val!$B${rows['psmed']}")
    bname(wb, "rel_use", f"Val!$B${rows['adj']}")
    bname(wb, "pe_rel_live", f"Val!$B${rows['pxpe']}")
    ws.column_dimensions["A"].width = 78; ws.column_dimensions["E"].width = 70
    for c in "BCD": ws.column_dimensions[c].width = 14
    return rows


# ====================================================================== RelHist
ALTROW = {a["key"]: 63 + i for i, a in enumerate(ALT)}   # RelHist 頁對照同業組合表的列號（上方逐季與讀數區固定少於 60 列）
def relhist(wb, ws):
    g = RELG
    ws["A1"] = "RelHist — 歷史相對倍數（共用庫讀值）：Fortinet ÷ 同業中位數的 PS 與 PSG 相對值；基準＝兩讀數幾何平均（Derived）"
    ws["A2"] = "來源：software_ai/data/relmult_hist/out/fortinet.json（" + RELJ["generated"] + "）；同業 " + "、".join(g["peers"]) + "；資料為共用庫自 StockAnalysis 季度比率頁取得。本頁數值為庫內讀值的逐點複製，改版時重讀 JSON。"
    ws["A3"] = RELJ["method"] + "。" + RELJ["align"] + "。" + RELJ["ttm_growth_method"]
    ws["A4"] = "套用（G6）：Comparable 主腿為同業 P/S × 本頁相對倍數 × 目標時點 TTM 營收 ÷ 目標時點基本股數，與 PS／PSG 相對值同口徑（相對值已內含利潤率差，不再套到盈餘型倍數）；前瞻本益比 Comparable 只作對照列。"
    for j, h in enumerate(["財季末（對齊日曆季末）", "實際財季末", "Fortinet 市銷率", "同業中位市銷率", "同業家數", "PS 相對值", "PSG 相對值"]):
        ws.cell(6, 1 + j, h).font = BOLD
    r0 = 7
    for i, (a, b) in enumerate(zip(g["ps_series"], g["psg_series"])):
        r = r0 + i
        ws.cell(r, 1, a["q"]); ws.cell(r, 2, a["actual"])
        for col, v in ((3, a["company"]), (4, a["peer_median"]), (5, a["n_peers"]), (6, a["rel"]), (7, b["rel"])):
            if v is not None:
                c = ws.cell(r, col, v); c.font = BLUE; c.number_format = "0.00"
    r = r0 + len(g["ps_series"]) + 1
    items = [("PS 讀數（歷史中位）", g["ps_reading"], "rel_ps"), ("PSG 讀數（歷史中位 × 現行 TTM 成長比）", g["psg_reading"], "rel_psg"),
             ("相對倍數基準 geo_base（兩讀數幾何平均）", g["geo_base"], "rel_med"), ("Sens 低（sens.low）", g["sens"]["low"], "rel_lo"), ("Sens 高（sens.high）", g["sens"]["high"], "rel_hi"),
             ("PS 單獨（ps_only）", g["sens"]["ps_only"], None), ("PSG 單獨（psg_only）", g["sens"]["psg_only"], None),
             ("PS 歷史最低／最高（係數的上下界）", g["ps_stats"]["min"], "rel_pmin"), ("", g["ps_stats"]["max"], "rel_pmax"), ("PSG 歷史最低／最高", g["sens"]["psg_low"], None), ("", g["sens"]["psg_high"], None),
             ("兩讀數差異（|PSG ÷ PS − 1|）", g["divergence"], "rel_div_v"), ("差異是否超過 30%（1＝是）", 1 if g["divergence_gt_30pct"] else 0, "rel_div"),
             ("成長比（本公司 ÷ 同業中位，TTM；NTM 未取得）", g["growth_ratio"]["value"], "rel_gr"), ("本公司 TTM 營收年增", g["growth_ratio"]["company_g"], None), ("同業中位 TTM 營收年增", g["growth_ratio"]["peer_median_g"], None),
             ("有效點數 PS", g["valid_points"]["ps"], None), ("有效點數 PSG", g["valid_points"]["psg"], None)]
    for lab, v, nm in items:
        ws.cell(r, 1, lab); c = ws.cell(r, 2, v); c.font = BLUE; c.number_format = "0.00"
        if nm: bname(wb, nm, f"RelHist!$B${r}")
        r += 1
    ws.cell(r, 1, "base_source"); ws.cell(r, 2, g["base_source"]); r += 1
    ws.cell(r, 1, "本公司現行前瞻本益比相對值（資料商，Val 頁；對照，不進基準）"); c = ws.cell(r, 2, "=pe_rel_live"); c.number_format = "0.00"
    assert r < 60, r
    ws.cell(61, 1, "對照同業組合：各組合的同業中位 P/S（價格日 " + PXD + "）與以同一批歷史資料重算的相對倍數（Derived；data/tools/relmult_hist.py；只作對照）").font = BOLD
    for j, h in enumerate(["組合", "同業中位 P/S", "相對倍數（已夾在歷史範圍內）", "未夾住的相對倍數", "歷史最低", "歷史最高", "同業"]): ws.cell(62, 1 + j, h).font = BOLD
    for a in ALT:
        rr = ALTROW[a["key"]]; ws.cell(rr, 1, a["label"]); ws.cell(rr, 7, "、".join(a["peers"]))
        for j, k in enumerate(("ps_med", "rel", "geo", "lo", "hi")): c = ws.cell(rr, 2 + j, a[k]); c.font = BLUE; c.number_format = "0.00"
    ws.column_dimensions["A"].width = 70
    for c in "BCDEFG": ws.column_dimensions[c].width = 18


# ====================================================================== RevDCF
def revdcf(wb, ws, R, V):
    ws["A1"] = "RevDCF — 反向 DCF：現價隱含什麼（情境 B；DCF 單法；封閉解，因 EV 對核心 Non-GAAP 營業利益率為線性）"
    ws["A2"] = "只解一個變數：核心 Non-GAAP 營業利益率起點（其後每年改善路徑不動，含終值與 FY2026 第四季）；其餘輸入不動。反解值是「DCF 目標價＝現價」的點，不是評等門檻（第 4 條）；加權目標價另含同業 P/S，不在此解。"
    rows = {}
    def put(key, label, f, fmt="#,##0.00", note=""):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, label); c = ws.cell(r, 2, f); c.number_format = fmt
        if note: ws.cell(r, 3, note)
    put.r = 4
    P = lambda k: f"PL!C{R[k]}"
    put("px", "現價", "=px")
    put("vv", "現價折回評價日的每股價值（以 ke 折現）", "=px/(1+ke)^((px_date-val_date)/365)")
    put("shv", "評價日股數（百萬）", "=" + P("shv"), "#,##0.0")
    put("evt", "現價隱含企業價值 EV（US$M）", "=B{vv}*B{shv}-" + P("ncash"), "#,##0")
    put("evb", "模型 EV（情境 B）", "=" + P("ev"), "#,##0")
    put("d1", "每 1 個百分點核心率對 EV 的影響（FY2026 第四季＋明確期）", "=0.01*(1-tax_dcf)*(PL!E%d*PL!E%d+SUMPRODUCT((PL!F%d:K%d+PL!F%d:K%d),PL!F%d:K%d))" % (R["q4rev"], R["dfm"], R["rev"], R["rev"], R["eros"], R["eros"], R["dfm"], R["dfm"]), "#,##0")
    put("d2", "每 1 個百分點核心率對 EV 的影響（終值）", "=IF(tv_alt=1,0,0.01*(PL!K%d+PL!K%d)*(1+g)*(1-tax_dcf)*(1-g/%s)/(wacc-g)/(1+wacc)^%s)" % (R["rev"], R["eros"], P("ronic"), P("tdtv")), "#,##0")
    put("m0", "模型核心 Non-GAAP 營業利益率", "=nm_0", "0.0%")
    put("m1", "現價隱含核心 Non-GAAP 營業利益率起點（改善路徑不動）", "=B{m0}+(B{evt}-B{evb})/(B{d1}+B{d2})*0.01", "0.0%")
    put("pvx", "明確期 FCFF 現值（情境 B；US$M）", "=" + P("pvx"), "#,##0")
    put("tvn", "現價所需終值（FY2032 年底，US$M）", "=(B{evt}-B{pvx})*(1+wacc)^" + P("tdtv"), "#,##0")
    put("tvm", "模型終值（FY2032 年底，US$M）", "=" + P("tv"), "#,##0")
    put("qq", "所需終值 × (WACC − g) ÷ 終端年 NOPAT（＜1 才有 RONIC 解）", "=B{tvn}*(wacc-g)/" + P("nopat33"), "0.00")
    put("rq", "現價所需 RONIC（其餘不動；模型取 WACC）", '=IF(B{qq}<1,g/(1-B{qq}),"無解")', "0.0%")
    put("m1x", "隱含 Non-GAAP 營業利益率 − 模型", "=B{m1}-B{m0}", "+0.0%;-0.0%")
    put("evs", "現價隱含 EV ÷ FY2027E 營收（情境 B）", "=B{evt}/PL!F%d" % R["rev"], "0.0")
    put("evs2", "模型 EV ÷ FY2027E 營收", "=B{evb}/PL!F%d" % R["rev"], "0.0")
    put("tvsh", "模型永續價值占 EV", "=" + P("tvsh"), "0.0%")
    put("sbc", "對照：FY2032 SBC 占營收（模型）", "=PL!K%d/PL!K%d" % (R["sbcx"], R["rev"]), "0.0%")
    put("note", "解讀", '=IF(B{m1}>1,"無解：核心 Non-GAAP 營業利益率須達 "&TEXT(B{m1},"0%")&"，超過 100%（營收全部變成利益也不夠）。RONIC＝WACC 時永續成長不增加價值（終值＝NOPAT×(1＋g)÷WACC），"&IF(ISNUMBER(B{rq}),"須 RONIC 達 "&TEXT(B{rq},"0.0%")&"（模型 "&TEXT(wacc,"0.0%")&"）或明確期營收與利益遠高於模型。","任何 RONIC 都不夠，須明確期營收與利益遠高於模型。"),"現價隱含核心 Non-GAAP 營業利益率 "&TEXT(B{m1},"0.0%")&"，"&IF(B{m1}>B{m0},"高於","低於")&"模型的 "&TEXT(B{m0},"0.0%")&"（差 "&TEXT(ABS(B{m1x})*100,"0.0")&" 個百分點）。")')
    for r in range(4, put.r):
        c = ws.cell(r, 2)
        if isinstance(c.value, str) and "{" in c.value: c.value = re.sub(r"\{(\w+)\}", lambda m: str(rows[m.group(1)]), c.value)
    ws.column_dimensions["A"].width = 70; ws.column_dimensions["B"].width = 16
    return rows

# ====================================================================== Recon
HOL = "DATE(2026,11,26)"   # 美國感恩節（NYSE 休市）：NETWORKDAYS 另扣除
def tdays(a, b="px_date"): return f"(NETWORKDAYS({a},{b},{HOL})-1)"

def recon(wb, ws, R, V):
    ws["A1"] = "Recon — 對帳：模型（情境 B）與公司指引、市場共識、實績的口徑對照；方向字樣由公式依數值組字（第 31、57 條）"
    r = 3; RC = {}
    def head(t, cols):
        nonlocal r
        ws.cell(r, 1, t).font = BOLD; r += 1
        for j, h in enumerate(cols): ws.cell(r, 1 + j, h).font = BOLD
        r += 1
    def row(key, vals, fmts=None):
        nonlocal r
        RC[key] = r
        for j, v in enumerate(vals):
            if v is None: continue
            c = ws.cell(r, 1 + j, v)
            if fmts and j < len(fmts) and fmts[j]: c.number_format = fmts[j]
        r += 1
    def rng(m, lo, hi, dec="0.0"):
        return (f'=IF({m}>{hi},"高於指引上緣 "&TEXT(({m}/{hi}-1)*100,"{dec}")&"%",IF({m}<{lo},"低於指引下緣 "&TEXT((1-{m}/{lo})*100,"{dec}")&"%","落在指引區間內"))')
    P = lambda k, col="E": f"PL!{col}{R[k]}"
    head("1. 合併層：FY2026 模型（情境 B，前三季實績＋第四季預測）對公司 2026-10-28 指引與共識（指引與共識只作對照，不進基準；X3）", ["項目", "模型（情境 B）", "指引低", "指引高", "共識", "判定（模型對指引）", "說明"])
    row("rev", ["FY2026 營收（US$M）", "=" + P("rev"), "=g_rev_lo", "=g_rev_hi", "=cons_rev26", rng("B{r}", "C{r}", "D{r}", "0.0"), "指引 2026-10-28（舊指引見 1b）；共識 43 家（StockAnalysis，頁面基準日 2026-11-25）；第四季 Product 與 Service 成長由 gq_4、gu_26 驅動，不向指引收斂"], [None, N0, N0, N0, N0])
    row("svc", ["FY2026 Service 營收（US$M）", "=" + P("svc"), "=g_svc_lo", "=g_svc_hi", None, rng("B{r}", "C{r}", "D{r}", "0.0"), "Service 指引由 5,180–5,220 下調為 5,150–5,170（舊新指引見 1b）"], [None, N0, N0, N0])
    row("nm", ["FY2026 Non-GAAP 營業利益率", "=" + P("ngm"), "=g_nm_lo", "=g_nm_hi", None, '=IF(B{r}>D{r},"高於指引上緣 "&TEXT((B{r}-D{r})*100,"0.0")&" 個百分點",IF(B{r}<C{r},"低於指引下緣 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點","落在指引區間內"))', "前九個月實績 37.4%，第四季取最近四季 37.4% 核心率"], [None, "0.0%", "0.0%", "0.0%"])
    row("eps", ["FY2026 Non-GAAP EPS（US$）", "=" + P("ngeps"), "=g_eps_lo", "=g_eps_hi", "=cons_eps26", rng("B{r}", "C{r}", "D{r}", "0.00"), "模型 FY2026 Non-GAAP EPS 為公式推算（前九個月 non-GAAP 淨利未取入）：(Non-GAAP 營業利益＋淨利息)×(1−18%)÷加權股數，與公司定義的差距見本列判定"], [None, "0.00", "0.00", "0.00", "0.00"])
    row("sh", ["FY2026 稀釋加權股數（百萬）", "=" + P("shavg"), "=g_sh_lo", "=g_sh_hi", None, rng("B{r}", "C{r}", "D{r}", "0.0"), "前三季實績加權 741.7 與第四季起點 742.6 的平均"], [None, "#,##0.0", "#,##0", "#,##0"])
    row("q4rev", ["2026 年第四季營收（US$M）", "=" + P("q4rev"), "=g_q4_rev_lo", "=g_q4_rev_hi", None, rng("B{r}", "C{r}", "D{r}", "0.0"), "Q4 指引 2026-10-28；模型 Product 年增 gq_4 與 Service 年增 gu_26 為 Assumed"], [None, N0, N0, N0])
    row("q4nm", ["2026 年第四季 Non-GAAP 營業利益率", "=" + P("q4ng") + "/" + P("q4rev"), "=g_q4_nm_lo", "=g_q4_nm_hi", None, '=IF(B{r}>D{r},"高於指引上緣 "&TEXT((B{r}-D{r})*100,"0.0")&" 個百分點",IF(B{r}<C{r},"低於指引下緣 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點","落在指引區間內"))', "模型 Q4 核心率＝最近四季核心率 nm_0"], [None, "0.0%", "0.0%", "0.0%"])
    row("rev27", ["FY2027 營收（US$M；公司不給下一年指引，未找到）", "=PL!F%d" % R["rev"], None, None, "=cons_rev27", '="共識 "&TEXT(E{r},"#,##0")&"：模型"&IF(B{r}>E{r},"高於","低於")&"共識 "&TEXT(ABS(B{r}/E{r}-1)*100,"0.0")&"%"', "共識只有「下一年」欄一個數字（家數與範圍付費牆後）；只作對照"], [None, N0, None, None, N0])
    row("eps27", ["FY2027 Non-GAAP EPS（US$）", "=PL!F%d" % R["ngeps"], None, None, "=cons_eps27", '="共識 "&TEXT(E{r},"0.00")&"：模型"&IF(B{r}>E{r},"高於","低於")&"共識 "&TEXT(ABS(B{r}/E{r}-1)*100,"0.0")&"%"', "同上；模型股數另依淨發行與買回推算"], [None, "0.00", None, None, "0.00"])
    r += 1
    head("1b. 指引沿革：FY2026 營收指引逐次並列（Interested-party，只作參照）", ["指引日", "低", "高", "中點", "中點變動", "第四季指引與 Q3 實績", "說明"])
    row("o0", ["2026-02-05（首次指引）", "=g_f0_rev_lo", "=g_f0_rev_hi", "=(B{r}+C{r})/2", None, None, "FY2025 Q4 新聞稿"], [None, N0, N0, N0])
    row("o1", ["2026-05-06", "=g_f1_rev_lo", "=g_f1_rev_hi", "=(B{r}+C{r})/2", '="+"&TEXT(D{r}-D%d,"#,##0")&"（"&TEXT(D{r}/D%d-1,"+0.0%%")&"）"' % (r - 1, r - 1), None, "2026 Q1 新聞稿"], [None, N0, N0, N0])
    row("o2", ["2026-07-29", "=g0_rev_lo", "=g0_rev_hi", "=(B{r}+C{r})/2", '="+"&TEXT(D{r}-D%d,"#,##0")&"（"&TEXT(D{r}/D%d-1,"+0.0%%")&"）"' % (r - 1, r - 1), None, "2026 Q2 新聞稿"], [None, N0, N0, N0])
    row("o3", ["2026-10-28（現行）", "=g_rev_lo", "=g_rev_hi", "=(B{r}+C{r})/2", '=TEXT(D{r}-D%d,"+#,##0;-#,##0")&"（"&TEXT(D{r}/D%d-1,"+0.0%%;-0.0%%")&"）"' % (r - 1, r - 1), '="Q3 實績營收 "&TEXT(h_q326_rev,"#,##0")&" 對 Q3 指引 "&TEXT(g3_rev_lo,"#,##0")&"–"&TEXT(g3_rev_hi,"#,##0")&"："&IF(h_q326_rev>g3_rev_hi,"高於上緣 "&TEXT((h_q326_rev/g3_rev_hi-1)*100,"0.0")&" 個百分點","未超過上緣")', "2026 Q3 新聞稿；FY2026 營收指引中點逐次上調（見中點變動欄）"], [None, N0, N0, N0])
    row("o4", ["Q3 實績 Non-GAAP 營業利益率對 Q3 指引", "=g3_nm_lo", "=g3_nm_hi", "=h_q326_ngebit/h_q326_rev", None, '=IF(D{r}>C{r},"高於指引上緣 "&TEXT((D{r}-C{r})*100,"0.0")&" 個百分點","落在或低於指引上緣")', "實績取 8-K 新聞稿"], [None, "0.0%", "0.0%", "0.0%"])
    row("o5", ["Q3 實績 Non-GAAP EPS（US$）對 Q3 指引", "=g3_eps_lo", "=g3_eps_hi", "=h_q326_ngeps", None, '=IF(D{r}>C{r},"高於指引上緣 "&TEXT((D{r}/C{r}-1)*100,"0.0")&"%","落在或低於指引上緣")', "公司自訂 non-GAAP"], [None, "0.00", "0.00", "0.00"])
    r += 1
    head("1c. 2026 Q3 實績與模型第四季假設的關係（量測；不改值，不向指引收斂）", ["項目", "Q3 實績", "上一年同季", "模型第四季／全年", "參照", "判讀（公式組字）", "說明"])
    row("c_prod", ["Product 營收年增", "=h_q326_prod/h_q325_prod-1", None, "=gq_4", '="前三季年增 "&TEXT(h_n26_prod/h_n25_prod-1,"0.0%")', '="模型第四季年增 "&TEXT(D{r},"0%")&"，"&IF(D{r}<B{r},"低於","不低於")&" Q3 實績 "&TEXT(B{r},"0%")&"；Q3 單季 Product 營收季減 "&TEXT(1-h_q326_prod/Q!D15,"0.0%")&"（對 Q2 "&TEXT(Q!D15,"0.0")&"），Product 毛利率 Q3 "&TEXT(h_q326_pgm,"0.0%")&" 對上年同季 "&TEXT(h_q325_pgm,"0.0%")', "gq_4 區間 12%–40%；上緣取前三季趨勢，下緣在公司指引隱含值以下；Q3 與 Q2 季減原因公司未量化"], [None, "0.0%", "0.0%", "0.0%"])
    row("c_svc", ["Service 營收年增", "=h_q326_svc/h_q325_svc-1", None, "=gu_26", '="前九個月年增 "&TEXT(h_n26_svc/h_n25_svc-1,"0.0%")', '="模型第四季單位數年增 "&TEXT(D{r},"0.0%")&"，Q3 實績 "&TEXT(B{r},"0.0%")', "每單位營收 FY2026 起點不變，故 Service 年增＝單位數年增"], [None, "0.0%", None, "0.0%"])
    row("c_nm", ["Non-GAAP 營業利益率", "=h_q326_ngebit/h_q326_rev", "=h_q325_ngebit/h_q325_rev", "=nm_0", '="Q4 指引 "&TEXT(g_q4_nm_lo,"0.0%")&"–"&TEXT(g_q4_nm_hi,"0.0%")', '="Q3 "&TEXT(B{r},"0.0%")&"（上年同季 "&TEXT(C{r},"0.0%")&"），模型 Q4 與 FY2027 起點 "&TEXT(D{r},"0.0%")&"（最近四季）"', "nm_0 取最近四季，不取單季"], [None, "0.0%", "0.0%", "0.0%"])
    row("c_sbc", ["SBC ÷ 營收", "=h_q326_sbc/h_q326_rev", "=h_q325_sbc/h_q325_rev", "=sbc_pct", "Sens 區間 3%–5%", '="Q3 "&TEXT(B{r},"0.0%")&"、上年同季 "&TEXT(C{r},"0.0%")&"，模型起點（最近四季）"&TEXT(D{r},"0.0%")', "Q3 營收高成長使 SBC 占營收單季偏低；不調基準"], [None, "0.0%", "0.0%", "0.0%"])
    row("c_am", ["收購無形資產攤銷（US$M）", "=h_q326_amort", "=h_q325_amort", "=amort_run", "—", '="Q3 年化 "&TEXT(4*B{r},"#,##0.0")&"；模型年攤銷 "&TEXT(D{r},"#,##0.0")&"（受 2026-09-30 剩餘餘額 "&TEXT(h_n26_intang,"0.0")&" 限制）"', "年化 Q3 單季值；上一年同季 13.1"], [None, "0.0", "0.0", "0.0"])
    row("c_bill", ["Billings（US$M；公司定義）", "=h_q326_bill", "=h_q325_bill", None, '="Q4 指引 "&TEXT(g_q4_bill_lo,"#,##0")&"–"&TEXT(g_q4_bill_hi,"#,##0")', '="Q3 年增 "&TEXT(B{r}/C{r}-1,"0.0%")&"；模型不預測 Billings（驅動變數是 Service 單位與 Product 成長）"', "Billings 為公司定義的非 GAAP 指標，Interested-party"], [None, N0, N0])
    row("c_fcf", ["前九個月自由現金流率（公司定義）", "=h_n26_fcf/h_n26_rev", "=h_n25_fcf/h_n25_rev", "=" + P("fcfm"), "—", '="前九個月 "&TEXT(B{r},"0.0%")&"、上年同期 "&TEXT(C{r},"0.0%")&"；模型 FY2026 全年 "&TEXT(D{r},"0.0%")&"（前九個月實績加第四季預測）"', "營運資金（遞延收入）季節性使前九個月自由現金流率高於全年"], [None, "0.0%", "0.0%", "0.0%"])
    r += 1
    head("2. 逐分部（Product 與 Service；FY2025 實績對帳）", ["項目", "模型欄 FY2025", "公司揭露", "差額", None, "指引／共識", "說明"])
    row("p", ["Product", "=PL!D%d" % R["prod"], "=h_prod_25", "=B{r}-C{r}", None, "未找到（公司不給分部指引）", "歷史＝公司揭露"], [None, N0, N0, "0.0"])
    row("s", ["Service", "=PL!D%d" % R["svc"], "=h_svc_25", "=B{r}-C{r}", None, "指引見第 1 節", ""], [None, N0, N0, "0.0"])
    row("t", ["合併營收", "=PL!D%d" % R["rev"], "=h_rev_25", "=B{r}-C{r}", None, "", ""], [None, N0, N0, "0.0"])
    row("q", ["FY2025 四季合計 − 全年（Product／Service／合併營收）", "=Q!I4", "=Q!I5", "=Q!I6", None, "Q 頁", "四個值皆應為 0"], [None, "0.0", "0.0", "0.0"])
    row("q26", ["2026 前三季合計 − 9M 2026（Product／Service／合併營收）", "=Q!I15", "=Q!I16", "=Q!I17", None, "Q 頁", "三個值皆應為 0"], [None, "0.0", "0.0", "0.0"])
    r += 1
    head("3. 利益調節與營收組成（Derived）", ["項目", "值", None, None, None, "說明", "出處"])
    row("org", ["有機營收年增（併購貢獻）", "未找到", None, None, None, "10-K、10-Q 未揭露併購營收貢獻；FY2026 前九個月營收年增 22.1%，Fortinet 近年無大型併購（最近一筆為 2026 年小型購併，金額未取）", "未查證項目：併購貢獻"], [None])
    row("bridge", ["GAAP 營業利益調節（FY2024、FY2025）－公司揭露", "=PL!C%d" % R["chk5"], "=PL!D%d" % R["chk5"], None, None, "應為 0（FY2025 調節項已含 IP 事項利益 10.4）", "Non-GAAP 調節表"], [None, "0.0", "0.0"])
    row("sbcm", ["TTM GAAP 營業利益率 vs Non-GAAP 營業利益率", "=h_ttm_ebit/h_ttm_rev", "=h_ttm_ngebit/h_ttm_rev", None, None, '="差 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點，主要為股票薪酬 "&TEXT(h_ttm_sbc/h_ttm_rev,"0.0%")&" 與攤銷"', ""], [None, "0.0%", "0.0%"])
    row("prodmix", ["Product 營收占比", "=PL!D%d/PL!D%d" % (R["prod"], R["rev"]), "=PL!E%d/PL!E%d" % (R["prod"], R["rev"]), "=PL!K%d/PL!K%d" % (R["prod"], R["rev"]), None, '="FY2025 "&TEXT(B{r},"0.0%")&"，FY2026 模型 "&TEXT(C{r},"0.0%")&"，FY2032 模型 "&TEXT(D{r},"0.0%")', "硬體與服務並存：Product 毛利率低於 Service，占比上升會拉低毛利率；模型以核心 Non-GAAP 營業利益率驅動，占比不直接改利益率"], [None, "0.0%", "0.0%", "0.0%"])
    r += 1
    head("4. 同業可比性（皆 US GAAP；每組不足 8 家不做迴歸，X8；P/S 價格日 " + PSDATES["PANW"] + " 至 " + max(PSDATES.values()) + "，與現價日 " + PXD + " 的交易日差見 E 欄；前瞻本益比價格日較舊（2026-11-13 至 11-25，逾期，只作對照））", ["同業", "P/S（x）", "前瞻本益比（x）", "價格日", "與現價日交易日差", "會計口徑", "說明"])
    for tk, ps, pe, dd in (("Palo Alto Networks（PANW）", "ps_pa", "pe_p", "psd_pa"), ("Check Point（CHKP）", "ps_c", "pe_c", "psd_c"), ("Zscaler（ZS；併購標的，不進中位）", "ps_z", "pe_z", "psd_z"), ("CrowdStrike（CRWD）", "ps_cr", "pe_n", "psd_cr")):
        row("peer_" + tk[:3], [tk, "=" + ps, "=" + pe, "=" + dd, "=" + tdays(dd), "US GAAP；租賃為營業租賃", "P/S 讀共用庫 peer_ps 檔（價格日欄為 P/S 價格日）；前瞻本益比取 StockAnalysis.com 統計頁，價格日較舊（見 In 頁）；成長率與利益率未取得同口徑，故不調整"], [None, "0.00", "0.00", "yyyy-mm-dd", "0"])
    row("pemed", ["同業中位數（3 家，不含 Zscaler）", "=ps_med", "=pe_med", None, None, "", "P/S 為 Comparable 主腿；前瞻本益比只作對照"], [None, "0.00", "0.00"])
    row("ftnt", ["Fortinet（FTNT；本公司，不進中位）", "=Val!B%d" % V["psf"], "=pe_f", None, None, "US GAAP", '="FTNT 現價 P/S 為同業中位的 "&TEXT(B{r}/B{m},"0.00")&" 倍；歷史相對倍數基準 "&TEXT(rel_med,"0.00")'.replace("{m}", str(RC["pemed"]))], [None, "0.00", "0.00"])
    ws.cell(RC["ftnt"], 4).value = "=px_date"; ws.cell(RC["ftnt"], 4).number_format = "yyyy-mm-dd"
    row("pemod", ["FTNT 現價 ÷ 模型 FY2027 Non-GAAP EPS（情境 B）", "=Val!B%d" % V["pemod"], None, None, None, "分母：模型情境 B、FY2027（曆年）", "倍數分母標示（第 43 條）"], [None, "0.00"])
    r += 1
    head("5. Tokenomics 讀值（只讀快照，不自行估價）", ["項目", "值", None, None, None, "說明", "出處"])
    row("tkv", ["快照版本", TK["source"]["version"], None, None, None, "commit " + TK["source"]["commit"][:10], "software_ai/fortinet/data/tokenomics_snapshot_v22.0.json"])
    row("tk1", ["取用層級每成功任務推論成本（市場價，US$/次）", "=TK!C11", None, None, None, "", "TK 頁"], [None, "0.0000"])
    row("tk2", ["對照：全成本（模型商自做成本下限，US$/次）", "=TK!C12", None, None, None, "", "TK 頁；只作對照"], [None, "0.0000"])
    row("tk3", ["FY2032 推論成本增量 ÷ 營業成本（情境 B）", "=" + P("infsh", "K"), None, None, None, "", "PL 頁"], [None, "0.000%"])
    r += 1
    head("6. DCF 股票薪酬加回讀數（只作對照，不進加權目標價；G 節規格）", ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明", "出處"])
    row("sb1", ["DCF（股票薪酬費用化，標準）目標價", "=Val!B%d" % V["scndcf"], "=Val!C%d" % V["scndcf"], "=Val!D%d" % V["scndcf"], "=Val!B%d" % V["tpdcf"], "標準規格：股票薪酬費用化、RONIC＝WACC", "Val 頁"], [None, "0.00", "0.00", "0.00", "0.00"])
    row("sb2", ["DCF（股票薪酬加回）每股價值（評價日）", "=Val!B%d" % V["vpsb"], "=Val!C%d" % V["vpsb"], "=Val!D%d" % V["vpsb"], None, "FCFF 與終端 NOPAT 都加回 SBC", "PL 頁"], [None, "0.00", "0.00", "0.00"])
    row("sb3", ["DCF（股票薪酬加回）目標價", "=Val!B%d" % V["scnsb"], "=Val!C%d" % V["scnsb"], "=Val!D%d" % V["scnsb"], "=Val!B%d" % V["tpsb"], '="加回後 "&TEXT(E{r},"0")&" 美元，為標準 DCF 的 "&TEXT(E{r}/E{rm2},"0.0")&" 倍、現價的 "&TEXT(E{r}/px,"0%")&"；股數未計未來發行，只作對照"', "Val 頁"], [None, "0.00", "0.00", "0.00", "0.00"])
    r += 1
    head("6b. DCF 與 Comparable 落差分解（加權；US$/股，目標時點；G12 第 3 條）", ["項目", "值", None, None, None, "說明", "口徑"])
    wttm = "(tp_wA*Val!B%d+tp_wB*Val!C%d+tp_wC*Val!D%d)" % ((V["ttm"],) * 3)
    row("g0", ["DCF 目標價（標準，股票薪酬費用化）", "=Val!B%d" % V["tpdcf"], None, None, None, "三情境加權", "DCF"], [None, "0.00"])
    row("g1", ["＋ 股票薪酬項（加回版 DCF − 標準 DCF）", "=Val!B%d-Val!B%d" % (V["tpsb"], V["tpdcf"]), None, None, None, "股票薪酬在 DCF 當費用扣除；P/S 主腿是股權口徑，不扣股票薪酬", "DCF 加回版 − DCF 標準"], [None, "0.00"])
    row("g2", ["＝ DCF 目標價（股票薪酬加回）", "=B%d+B%d" % (RC["g0"], RC["g1"]), None, None, None, "只作對照，不進加權目標價", "DCF"], [None, "0.00"])
    row("g3", ["＋ 殘差（Comparable 以現行相對值 − DCF 加回版）", "=B%d-B%d" % (r + 1, RC["g2"]), None, None, None, '="殘差 "&TEXT(B{r},"0.0")&" 美元為市場以現行 P/S 隱含的成長持續期與報酬率，與 DCF 的 RONIC＝WACC 假設之差；分不出來（本模型無法再拆成成長、折現率與報酬率）"', "不可再拆"], [None, "0.00"])
    row("g4", ["＝ Comparable（以本公司現行 P/S 相對值，不做歷史調整）", "=Val!B%d*%s/PL!C%d" % (V["psf"], wttm, R["shb"]), None, None, None, '="本公司現行 P/S "&TEXT(Val!B%d,"0.00")&" 為同業中位 "&TEXT(ps_med,"0.00")&" 的 "&TEXT(Val!B%d/ps_med,"0.00")&" 倍"' % (V["psf"], V["psf"]), "股權口徑；不加淨現金、不扣股票薪酬"], [None, "0.00"])
    row("g5", ["＋ 相對倍數由現行值回到歷史中位所隱含的重估", "=Val!B%d-B%d" % (V["tpcmp"], RC["g4"]), None, None, None, '="歷史相對倍數基準 "&TEXT(rel_use,"0.00")&" 對現行 "&TEXT(Val!B%d/ps_med,"0.00")&"：回到歷史中位使 Comparable "&IF(B{r}<0,"下修","上修")&" "&TEXT(ABS(B{r}),"0.0")&" 美元"' % V["psf"], "Derived"], [None, "0.00"])
    row("g6", ["＝ Comparable 目標價（同業 P/S 法，三情境加權）", "=B%d+B%d" % (RC["g4"], RC["g5"]), None, None, None, '="與 Val 頁差 "&TEXT(B{r}-Val!B%d,"0.00")&"（應為 0）"' % V["tpcmp"], "Comparable"], [None, "0.00"])
    row("g7", ["Comparable − DCF 目標價（加權）", "=B%d-B%d" % (RC["g6"], RC["g0"]), None, None, None, "上列股票薪酬項、殘差與重估三段相加（重估正負依本公司現行 P/S 相對值與歷史基準的高低）", "Derived"], [None, "0.00"])
    r += 1
    head("7. 風險登錄（未建模或只在 Sens 的風險；第 10、19 條）", ["風險", "是否建模", "理由", None, None, "觀察指標", None])
    for a, b, c_, d in [
        ("經銷商集中：2026 前九個月三家經銷商占營收 54%（27%、15%、12%），六家占應收 63%", "Sens（tail_dist，一次性流失案）", "流失機率與時點無證據；高案 10% 為 Assumed", "10-Q 經銷商集中度附註；Product 營收季變動"),
        ("硬體成本（記憶體等）上升壓縮 Product 毛利率：Q3 64.4%，上年同季 67.7%", "只在 nm_0 低案（33%）", "公司口述與 MD&A 未量化對利益率的影響", "Product 毛利率；Non-GAAP 營業利益率季度走勢"),
        ("硬體循環：FY2026 Product 前三季年增約 +43%（含漲價與 AI 基礎設施需求），FY2022 激增後 FY2023–FY2024 回落", "Analogy 區間（gp_27 −10% 至 +18%）", "上一輪回落 −1% 至 +8% 作類比；基準取激增後第一年 +8%；本輪原因（漲價、AI 基礎設施）是否持續無量測", "Product 營收與 Billings；經銷商庫存（公司未揭露）"),
        ("AI 原生與雲端／網路設備商內建基礎安全功能，價格侵蝕高於基準", "情境 C（P_e32_C）", "無直接量測", "Service 單位成長（RPO、遞延收入）、Billings"),
        ("所得稅：FDDEI 扣除與全球最低稅制影響現金稅率（2026 前九個月已付稅占稅前利益 14.9%）", "Sens（tax_dcf 14–21%）", "扣除的持續性與金額未取得", "10-Q 所得稅附註與已付所得稅"),
        ("併購：2026 年有小型購併，金額與營收貢獻未取", "否", "未找到", "10-Q 企業合併附註"),
    ]:
        row("risk", [a, b, c_, None, None, d, None])
    ws.column_dimensions["A"].width = 78
    for c in "BCDE": ws.column_dimensions[c].width = 18
    ws.column_dimensions["F"].width = 60; ws.column_dimensions["G"].width = 60
    for rr in range(3, r):
        for cc in range(1, 8):
            cell = ws.cell(rr, cc)
            if isinstance(cell.value, str) and "{r}" in cell.value: cell.value = cell.value.replace("{r}", str(rr)).replace("{rm2}", str(rr - 2))
    return RC

# ====================================================================== 案例
def val(x, key=None):
    if x is None: return None
    if isinstance(x, (int, float)): return float(x)
    if isinstance(x, str) and x in ("=rel_med", "=rel_lo", "=rel_hi"):
        return {"=rel_med": RELG["geo_base"], "=rel_lo": RELG["sens"]["low"], "=rel_hi": RELG["sens"]["high"]}[x]
    if isinstance(x, str) and x.startswith("="):
        return float(eval(x[1:], {"MEDIAN": lambda *a: sorted(a)[len(a) // 2] if len(a) % 2 else sum(sorted(a)[len(a)//2-1:len(a)//2+1]) / 2}))
    return None

def make_cases():
    """回傳 [(label, key, setting, lo_ov or None, hi_ov or None)]。每個有低／高區間的鍵一案；加群組案。"""
    out = []
    SKIP = {"cons_tp"}
    for it in IN:
        if it[0] == "sec": continue
        k, item, unit, lo, base, hi, *_ = it
        if k in SKIP: continue
        lov, hiv = val(lo, k), val(hi, k)
        try: bv = val(base, k)
        except Exception: bv = None
        if k in ("nm_0", "sbc_pct", "amort_run", "ysd", "dep_pct", "cx_pct", "beta"):
            bv = {"nm_0": 2944.5 / 7880.9, "sbc_pct": 309.1 / 7880.9, "amort_run": 4 * 8.9, "ysd": 126.3 / ((2495.3 + 1087.2 + 339.7 + 5318.4) / 2),
                  "dep_pct": (152.0 - 50.7) / 6799.6, "cx_pct": (204.1 / 5304.8 + 378.9 / 5955.8 + 364.8 / 6799.6 + 255.6 / 7880.9) / 4, "beta": 0.67 * 1.04 + 0.33}[k]
        has_lo = lo is not None and lov != bv
        has_hi = hi is not None and hiv != bv
        if not (has_lo or has_hi): continue
        setting = f"{k} 取 {'低' if has_lo else ''}{'、' if has_lo and has_hi else ''}{'高' if has_hi else ''}值"
        if k in ("g_px", "P_tier", "ovh", "g_tok"): setting += "（高案為上界：只動成本一邊，未連動價格與路由）"
        out.append((item, k, setting, {k: lov} if has_lo else None, {k: hiv} if has_hi else None))
    b = {k: [it for it in IN if it[0] == k][0][4] for k in ("P_n32_B", "P_m32_B", "P_e32_B", "P_k32_B")}
    cs = {}
    for k in ("n32", "m32", "e32", "k32"):
        for L in "AC": cs[f"P_{k}_{L}"] = b[f"P_{k}_B"]
    out.append(("三情境 AI 參數同時取情境 B（情境分化歸零）", "scn_collapse", "P_n32、P_m32、P_e32、P_k32 的情境 A、C 都設成情境 B 的值", cs, None))
    fz = {}
    for L in "ABC":
        fz[f"P_n32_{L}"] = [it for it in IN if it[0] == "P_n26"][0][4]; fz[f"P_m32_{L}"] = [it for it in IN if it[0] == "P_m26"][0][4]
        fz[f"P_e32_{L}"] = [it for it in IN if it[0] == "P_e26"][0][4]; fz[f"P_k32_{L}"] = [it for it in IN if it[0] == "P_k26"][0][4]
    out.append(("凍結全部 AI 變數（代理身分數、加購、侵蝕、分析次數 FY2032 都等於 FY2026 值）", "ai_freeze", "P_n32、P_m32、P_e32、P_k32 三情境都設成 FY2026 值（0.05、2%、1%、4 次）；模型 API 單價與 token 路徑不動；用來看 AI 命題模組對目標價的貢獻（營收口徑的 AI 淨效果不等於對目標價的影響）", fz, None))
    out.append(("最樂觀疊加（費用率改善、SBC 下降、折現率下調、終值替代法同時取）", "best_stack", "nm_up 0.010、sbc_dn 0.006、wacc_adj −0.01、tv_alt 1 同時取；只有高案，用來檢驗 DCF 偏低是否為單一輸入造成（G3 第 3 條）", None, {"nm_up": 0.010, "sbc_dn": 0.006, "wacc_adj": -0.01, "tv_alt": 1.0}))
    dbm = PSG["db_last_quarter"]["median"]
    out.append(("同業 P/S＝資料庫最近一季中位（對照）", "ps_db", "三家同業 P/S 都取共用庫最近一季中位 " + str(round(dbm, 3)) + "（季末 " + PSG["db_last_quarter"]["q"] + "）", {"ps_pa": dbm, "ps_c": dbm, "ps_cr": dbm}, None))
    out.append(("歷史相對倍數：PS 單獨（共用庫 ps_only）", "rel_ps_only", "rel_adj 取 PS 讀數", None, {"rel_adj": RELG["sens"]["ps_only"]}))
    out.append(("歷史相對倍數：PSG 單獨（共用庫 psg_only）", "rel_psg_only", "rel_adj 取 PSG 讀數", None, {"rel_adj": RELG["sens"]["psg_only"]}))
    out.append(("價格與成本聯動（路由到便宜模型）", "cost_link", "P_tier 取 1（最低層級）且 g_px 取低值；低案＝聯動降本，高案＝層級 3 且單價不降", {"P_tier": 1.0, "g_px": -0.5}, {"P_tier": 3.0, "g_px": 0.0}))
    out.append(("現金流折現上緣（終值改用 FCFF、營運資金流入用最近四季 0.71，同時取）", "dcf_hi", "tv_alt 1、nwc_r 0.71；只有高案。另外 Zscaler 模型有五年延伸期、本模型沒有，粗估再加約 3 美元，未含在本案", None, {"tv_alt": 1.0, "nwc_r": 0.71}))
    out.append(("Product 路徑同時取低（硬體下行群組）", "hw_down", "gq_4、gp_27、gp_32 同時取低值：第四季年增 12%、FY2027 −10%、FY2032 +1%（群組低案；高案不設）", {"gq_4": 0.12, "gp_27": -0.10, "gp_32": 0.01}, None))
    return out


# ====================================================================== Sens
def sensitivity(wb, ws, V, sens, fp, rec_tp, build_id):
    ws["A1"] = "Sens — 敏感度：一次動一個輸入，整本重算（LibreOffice）後記錄目標價；本頁為建置快照（X6），不是活公式"
    ws["A2"] = "讀法：低案、高案＝In 頁敏感度低、敏感度高欄；加權目標價＝DCF 與 Comparable（P/S）依 w 加權。群組案「三情境 AI 參數同時取情境 B」說明情境分化的貢獻。每 MW 持有成本群組不適用：本模型不讀 Tokenomics 每 MW 持有成本。"
    ws["A3"] = "build_id"; ws["D3"] = build_id
    ws["A4"] = "模型狀態"
    ws["A5"] = "輸入指紋（敏感度重算時記錄；In 頁 D 至 F 欄數值合計）"; ws["D5"] = fp
    ws["A6"] = "輸入指紋（即時）"; ws["D6"] = f"=SUM(In!D4:F{INLAST})"
    ws["A7"] = "基準加權目標價（敏感度重算時記錄）"; ws["D7"] = rec_tp
    ws["A8"] = "基準加權目標價（即時）"; ws["D8"] = f"=Val!B{V['tp']}"
    ws["D4"] = '=IF(AND(ISNUMBER(D5),ISNUMBER(D7),ABS(D6-D5)<=0.000001*MAX(1,ABS(D5)),ABS(D8-D7)<0.005),"CURRENT","STALE")'
    ws["A9"] = "WACC 加減、永續成長率、β、股權風險溢酬、資本支出、終值替代法、股票薪酬占營收下降路徑、營運資金比都在下表各有一列；DCF 單法與 Comparable 單法並列。"
    hdr = 11
    for j, h in enumerate(["案例", "設定", "鍵", "低案加權目標價", "高案加權目標價", "低案 DCF 目標價", "高案 DCF 目標價", "低案 Comparable 目標價", "高案 Comparable 目標價"]): ws.cell(hdr, 1 + j, h).font = BOLD
    r = hdr + 1
    cases = make_cases()
    first = r
    for i, (label, key, setting, lo, hi) in enumerate(cases):
        ws.cell(r, 1, label); ws.cell(r, 2, setting); ws.cell(r, 3, key)
        if sens:
            res = sens["cases"][i]
            for j, side in enumerate(("low", "high")):
                v = res.get(side)
                if v:
                    for col, kk in ((4 + j, "tp"), (6 + j, "dcf"), (8 + j, "cmp")):
                        ws.cell(r, col, v[kk]).number_format = "#,##0.00"
        r += 1
    r += 1
    ws.cell(r, 1, "加權目標價相對基準（HTML 讀取）：案例目標價 ÷ 基準加權目標價 − 1").font = BOLD
    t0 = r; r += 1
    for j, h in enumerate(["案例", "低案相對基準", "高案相對基準"]): ws.cell(r, 1 + j, h).font = BOLD
    r += 1
    for i in range(len(cases)):
        src = first + i
        ws.cell(r, 1, f"=A{src}")
        ws.cell(r, 2, f'=IF(ISNUMBER(D{src}),D{src}/$D$7-1,"")').number_format = "+0.0%;-0.0%"
        ws.cell(r, 3, f'=IF(ISNUMBER(E{src}),E{src}/$D$7-1,"")').number_format = "+0.0%;-0.0%"
        r += 1
    ws.cell(r + 1, 1, "未涵蓋說明：he_all（IF_HoldEcon 四世代）不適用本模型；cons_tp 低高值只作對照，不進模型。")
    ws.column_dimensions["A"].width = 60; ws.column_dimensions["B"].width = 46
    for c in "DEFGHI": ws.column_dimensions[c].width = 16
    ws._t0 = t0


# ====================================================================== README
def readme(wb, ws, RW, V, build_id, sens):
    R = RW["PL"]
    ws["A1"] = f"{build_id}｜Fortinet（FTNT）個股模型 v{VER}｜命題（原型 P 按防護範圍計價）＋營收線（Product 硬體、Service 訂閱與支援）→ 損益表｜FCFF DCF 與同業 P/S 各半"
    ws["A2"] = ('="資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"；成品日 ' + VDATE[:4] + "-" + VDATE[4:6] + "-" + VDATE[6:] + '；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（讀共用資料檔 closes_' + PX.DATE + '.csv；與現價日相差超過 2 個交易日者標逾期：無風險利率 "&TEXT(rf_date,"yyyy-mm-dd")&"，相差 "&' + tdays("rf_date") + '&" 個交易日，"&IF(' + tdays("rf_date") + '>2,"逾期，不動（工作單 G10-3）","未逾期")&"；同業 P/S 最舊價格日 "&TEXT(ps_date,"yyyy-mm-dd")&"，相差 "&' + tdays("ps_date") + '&" 個交易日，"&IF(' + tdays("ps_date") + '>2,"逾期，沿用共用庫資料（工作單 G10-3）","未逾期")&"；同業前瞻本益比價格日 2026-11-13 至 11-25，逾期，只作對照；共識見各列日期；NETWORKDAYS 已扣 2026-11-26 感恩節）"')
    rows = {}
    def put(key, f):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, f)
    put.r = 4
    v = lambda k, c="B": f"Val!{c}{V[k]}"
    tx = lambda ref, f: f'TEXT({ref},"{f}")'
    PLc = lambda k, c="K": f"PL!{c}{R[k]}"
    put("hero", '="估值評等"&' + v("vrate") + '&"；投資建議"&' + v("rec") + '&"。加權目標價 "&' + tx(v("tp"), "0") + '&" 美元對現價 "&' + tx(v("px"), "0.00") + '&" 美元（"&TEXT(px_date,"yyyy-mm-dd")&" 收盤）"&' + tx(v("up"), "+0%;-0%") + '&"；DCF "&' + tx(v("tpdcf"), "0") + '&"、Comparable（P/S）"&' + tx(v("tpcmp"), "0") + '&"、賣方共識 "&' + tx("cons_tp", "0") + '&"。條件：核心營業利益率每年小幅改善、SBC 占營收逐年下降（歷史規模經濟，Sens 有全期持平案）；"&IF(RevDCF!B{m1}>1,"反向 DCF 無解（所需營業利益率 "&TEXT(RevDCF!B{m1},"0%")&"，超過 100%）","現價隱含核心營業利益率 "&TEXT(RevDCF!B{m1},"0%")&"，模型 "&TEXT(nm_0,"0%"))&"。DCF（RONIC＝WACC）假設無持續競爭優勢，Comparable 以同業倍數隱含優勢延續，兩法假設相反。失效條件：費用率與同業估值。"')
    put("rec", '="同業只有 3 家（PANW、CHKP、CRWD），評等不穩。Zscaler 已宣布由 CrowdStrike 換股收購，三種處理並列：剔除（基準）"&' + tx(v("tp"), "0") + '&" 美元、"&' + v("vrate") + '&"；改用公告前股價 "&' + tx(v("alt_pre"), "0") + '&" 美元、"&' + v("altr_pre") + '&"；保留最新收盤 "&' + tx(v("alt_keep"), "0") + '&" 美元、"&' + v("altr_keep") + '&"。連同其他組合，加權目標價落在 "&' + tx(v("alt_min"), "0") + '&"–"&' + tx(v("alt_max"), "0") + '&" 美元。上檔空間 "&' + tx(v("up"), "+0%;-0%") + '&"：DCF 貢獻 "&' + tx(v("attr_d"), "+0%;-0%") + '&"、同業中位倍數 "&' + tx(v("attr_c1"), "+0%;-0%") + '&"、歷史相對倍數調整 "&' + tx(v("attr_c2"), "+0%;-0%") + '&"（三段相加）。"')
    put("t1", '="命題：AI 讓資安的受保護範圍從人與端點擴大到代理（非人類身分）與 AI 基礎設施流量，Service 營收（Security subscription 與 Technical support and other）＝ 受保護單位 × 每單位營收；問的是 AI 帶來的營收增量，能否大於定價侵蝕與推論成本。Fortinet 另有一條硬體 Product 營收（占營收 "&TEXT(' + PLc("prod", "E") + '/' + PLc("rev", "E") + ',"0%")&"，FY2026 模型），與 Service 並存，以成長路徑驅動，不在命題模組內。"')
    put("t2", '="營收線：Product 與 Service（10-K 固定揭露的兩條線），Service 再分 Security subscription 與 Technical support and other；單一應報導分部。命題模組只驅動 Service。"')
    put("t3", '="未做先驗（工作單 G 節：先驗跳過）；受保護單位數、每單位年價、模組數公司不揭露，只作比例尺（Assumed）；Fortinet 未揭露 ARR 或 token／代理任務量，故 AI 增量沒有可校準的揭露值（G2 第 1 條）。"')
    put("a1", '="問題一：AI 增量是否大於侵蝕與推論成本？答：情境 B 下 FY2032 AI 營收口徑淨效果（增量 − 侵蝕 − 推論成本；不是對目標價的影響）為 "&TEXT(PL!K' + str(R["ainet"]) + ',"#,##0")&" 百萬美元（情境 A "&TEXT(PL_A!K' + str(R["ainet"]) + ',"#,##0")&"、情境 C "&TEXT(PL_C!K' + str(R["ainet"]) + ',"#,##0")&"）；推論成本增量為 "&TEXT(PL!K' + str(R["dinf"]) + ',"#,##0")&" 百萬美元（占營業成本 "&TEXT(PL!K' + str(R["infsh"]) + ',"0.00%")&"），小於 AI 營收增量 "&TEXT(PL!K' + str(R["incr"]) + ',"#,##0")&"（另有定價侵蝕 "&TEXT(PL!K' + str(R["eros"]) + ',"#,##0")&"），淨效果主要由代理身分數、加購與侵蝕三個 Assumed 決定。這是營收口徑，容易讓人高估命題對估值的影響：凍結全部 AI 變數（Sens 的「凍結全部 AI 變數」案）加權目標價 "&IF(ISNUMBER(INDEX(Sens!$D:$D,MATCH("ai_freeze",Sens!$C:$C,0))),TEXT(INDEX(Sens!$D:$D,MATCH("ai_freeze",Sens!$C:$C,0)),"0.00")&"（"&TEXT(INDEX(Sens!$D:$D,MATCH("ai_freeze",Sens!$C:$C,0))/Val!B' + str(V["tp"]) + '-1,"+0.0%;-0.0%")&"）","待敏感度結果")&"，對目標價近乎中性；三情境分化歸零見 Sens 的「三情境 AI 參數同時取情境 B」案。"')
    put("a2", '="問題二：現價要求什麼？答：DCF 單法下，"&RevDCF!B{note}&"現價隱含 EV 為 FY2027E 營收的 "&TEXT(RevDCF!B{evs},"0.0")&" 倍。這是模型輸出，不是獨立證據。"')
    put("a3", '="問題三：硬體循環與 Service 單位成長何者決定結果？答：情境 B 的 FY2032 營收 "&TEXT(' + PLc("rev") + '/1000,"0.0")&" 十億美元，其中 Service "&TEXT(' + PLc("svc") + '/' + PLc("rev") + ',"0%")&"、Product "&TEXT(' + PLc("prod") + '/' + PLc("rev") + ',"0%")&"；Product 路徑同時取低（Sens 的硬體下行群組案）使加權目標價由 "&TEXT(' + v("tp") + ',"0")&" 降到 "&TEXT(INDEX(Sens!D:D,MATCH("hw_down",Sens!C:C,0)),"0")&" 美元；FY2026 Product 前三季年增 "&TEXT(h_n26_prod/h_n25_prod-1,"0%")&" 是否持續屬 Analogy。"')
    put("o1", '="1. 評等主要由估值決定：加權目標價 "&' + tx(v("tp"), "0.00") + '&" 美元、上檔空間 "&' + tx(v("up"), "+0.0%;-0.0%") + '&"（收支關卡"&' + v("gtxt") + '&"，FY2027–FY2031 自由現金流合計 "&' + tx(v("gate"), "#,##0") + '&" 百萬美元）；DCF "&' + tx(v("tpdcf"), "0") + '&"、Comparable "&' + tx(v("tpcmp"), "0") + '&" 美元，兩者"&IF(MAX(' + v("tpdcf") + ',' + v("tpcmp") + ')<' + v("px") + ',"都低於",IF(MIN(' + v("tpdcf") + ',' + v("tpcmp") + ')>' + v("px") + ',"都高於","一高一低於"))&"現價 "&' + tx(v("px"), "0.00") + '&" 美元。"')
    put("o2", '="2. DCF 的主要輸入：FY2032 SBC 占營收 "&TEXT(RevDCF!B{sbc},"0.0%")&"（NOPAT 扣 SBC、不加回；加回後 DCF "&' + tx(v("tpsb"), "0") + '&" 美元僅作對照）、FY2032 GAAP 營業利益率 "&TEXT(PL!K' + str(R["std_om"]) + ',"0.0%")&"；各輸入對 DCF 目標價的影響見 Sens 頁 DCF 欄（核心營業利益率低案至高案 "&TEXT(INDEX(Sens!F:F,MATCH("nm_0",Sens!C:C,0)),"0")&"–"&TEXT(INDEX(Sens!G:G,MATCH("nm_0",Sens!C:C,0)),"0")&" 美元）。"')
    put("o3", '="3. 營收成長的組成：FY2026 營收年增 "&TEXT(' + PLc("rev", "E") + '/' + PLc("rev", "D") + '-1,"0.0%")&"（Product "&TEXT(' + PLc("prod", "E") + '/' + PLc("prod", "D") + '-1,"0%")&"、Service "&TEXT(' + PLc("svc", "E") + '/' + PLc("svc", "D") + '-1,"0.0%")&"）；模型 FY2027 營收 "&TEXT(' + PLc("rev", "F") + '/1000,"0.0")&" 十億美元，"&Recon!F{rev27}&"。"')
    put("o4", '="4. Comparable 主腿為同業 P/S：中位 "&TEXT(ps_med,"0.00")&" 倍（3 家，最舊價格日 "&TEXT(ps_date,"yyyy-mm-dd")&"，與現價日相差 "&' + tdays("ps_date") + '&" 個交易日，"&IF(' + tdays("ps_date") + '>2,"逾期","未逾期")&"）× 歷史相對倍數（共用庫：PS 讀數 "&TEXT(rel_ps,"0.00")&"、PSG 讀數 "&TEXT(rel_psg,"0.00")&"，幾何平均 "&TEXT(rel_med,"0.00")&"，Sens "&TEXT(rel_lo,"0.00")&"–"&TEXT(rel_hi,"0.00")&"），與 PS／PSG 相對值同口徑；前瞻本益比 Comparable（中位 "&' + tx(v("pemed"), "0.0") + '&" 倍）只作對照、不進目標價。"&IF(rel_div=1,"兩讀數差異超過 30%，原因：成長比 "&TEXT(rel_gr,"0.00")&"。","兩讀數差異 "&TEXT(rel_div_v,"0%")&"，未超過 30%。")&"DCF（RONIC＝WACC）假設無持續競爭優勢，Comparable 沿用同業級倍數，隱含優勢延續，兩法假設相反，加權值是折衷。"')
    put("o5", '="5. AI 推論成本占比小但對價格路徑敏感：FY2032 增量占營業成本 "&TEXT(PL!K' + str(R["infsh"]) + ',"0.00%")&"（全成本對照 "&TEXT(PL!K' + str(R["infsh2"]) + ',"0.000%")&"）；模型 API 單價不再下降（Sens 的單價年變化高案）時 DCF 目標價由 "&TEXT(' + v("tpdcf") + ',"0")&" 降到 "&TEXT(INDEX(Sens!G:G,MATCH("g_px",Sens!C:C,0)),"0")&" 美元。可證偽指標：Service 毛利率走勢（2026 Q3 "&TEXT(h_q326_sgm,"0.0%")&"，上年同季 "&TEXT(h_q325_sgm,"0.0%")&"）。"')
    put("o6", '="6. 評等邊界：加權上檔空間 "&' + tx(v("up"), "+0.0%;-0.0%") + '&"，距最近評等邊界 "&' + tx(v("bdist"), "0.0") + '&" 個百分點；以下單一變動各自整本重算（Sens），是否翻評等見各項："&' + v("flip_a") + '&"；"&' + v("flip_b") + '&"；"&' + v("flip_c") + '&"；對照："&' + v("flip_e") + '&"；"&' + v("flip_f") + '&"。反方向："&' + v("flip_d") + '&"。Product 路徑下行不對稱：FY2026 Product 前三季單季年增 +40.5%／+51.9%／+36.8%（前九個月 "&TEXT(h_n26_prod/h_n25_prod-1,"+0%")&"）含 2026-03-02 漲價 5–20%、記憶體成本轉嫁與提前下單，基準 FY2027 年增取上一輪激增後第一年的 +8%，沒有回吐 FY2026 墊高的基數；上一輪第二年是 −1%。"')
    put("drv", '="驅動因子：Product＝上年 ×（1＋成長路徑）；Service＝受保護單位 × 每單位營收（R0 ×（1 − 侵蝕 ＋ 加購 ＋ 代理身分數 × 代理單價比））；兩項相加為合併營收；FY2026＝前三季實績＋第四季預測（第四季 Product 與 Service 成長輸入）。"')
    put("ver", '="v' + VER + '（2026-12-24）：(1) 同業比較每股改除以目標時點基本股數（前版除以含 RSU 的稀釋股數，與 P/S 的市值口徑不符）；(2) FY2027 Product 年增 +5% → +8%（上一輪激增後第一年，Analogy）；(3) Zscaler 已宣布被併購，移出同業（現價與歷史序列一起），同業由 4 家變 3 家；(4) 相對倍數夾在本公司近 20 季範圍內（本版未觸界）；(5) 並列 Zscaler 的三種處理、6 家組合與逐一拿掉一家的結果，每種組合重算自己的相對倍數；(6) 論述改寫：AI 淨效果為正但對估值影響小。"&"逐項影響見 software_ai/fortinet/README.md。DCF 標準 FCFF 至 FY2032，評價日 2026-09-30、FY2026 第四季為 stub；Sens 整本重算 "&COUNTA(Sens!C12:C71)&" 個鍵；未做先驗。"')
    put("dx", "DXPLACEHOLDER")
    put("ev", '="2026 Q3 事件（2026-10-28）：實績營收 "&TEXT(h_q326_rev,"#,##0")&" 百萬美元（年增 "&TEXT(h_q326_rev/h_q325_rev-1,"0%")&"，對 Q3 指引上緣 "&TEXT(h_q326_rev/g3_rev_hi-1,"+0.0%;-0.0%")&"），Product 年增 "&TEXT(h_q326_prod/h_q325_prod-1,"0%")&"、Service 年增 "&TEXT(h_q326_svc/h_q325_svc-1,"0.0%")&"；全年營收指引由 "&TEXT(g0_rev_lo,"#,##0")&"–"&TEXT(g0_rev_hi,"#,##0")&" 調整為 "&TEXT(g_rev_lo,"#,##0")&"–"&TEXT(g_rev_hi,"#,##0")&"（Service 指引下調）；模型 FY2026 營收 "&TEXT(' + PLc("rev", "E") + ',"#,##0")&"，"&Recon!F{rev}&"（第四季成長為 Assumed，未向指引收斂）。"')
    r = put.r + 1
    ws.cell(r, 1, "不適用與未做項目（工作單 G 節）").font = BOLD; r += 1
    for t in ["不適用：Wattonomics 對照與自用算力——理由：Fortinet 不自建 AI 算力，推論成本以向模型商購買的市場價計（Tokenomics 快照，只讀）。",
              "不適用：Tokenomics 每 MW 持有成本（IF_HoldEcon）群組與 he_all 案——理由：本模型不讀每 MW 成本。",
              "不適用：三層協調（Coord 頁、C0、兩讀數）——理由：非 Siliconomics 覆蓋。",
              "不適用：分部加總（SOTP）——理由：單一應報導分部；Comparable 以合併營收與同業中位 P/S。",
              "不適用：收支模組、反向 DCF 之外的融資瀑布——理由：淨現金為正（2026-09-30 現金與投資 5.3 十億美元對債務本金 0.5 十億美元），不以新債補缺口。",
              "未做：先驗（工作單 G 節 2026-11-16 23:27：先驗跳過）。",
              "下一版計畫：改讀 software_ai/unit_economics 的 P 原型輸出（本版 In 頁自建，變數名稱一致）。",
              "與 unit_economics 的差異：本模型的成本不隨價格侵蝕下降（侵蝕不減成本），unit_economics 的 cogsx 隨淨營收；推論成本與 AI 增量取相對 FY2026 的差；Fortinet 有硬體 Product 營收，unit_economics 無此線。",
              '="承重 Assumed／Analogy 與可證偽指標：(1) 受保護代理身分數與加購（FY2032 情境值）——可證偽：公司揭露非人類身分或 AI 基礎設施安全產品營收；(2) 價格侵蝕（FY2032 情境值）——Service 毛利率與 RPO、遞延收入成長；(3) Product 路徑（FY2027 與 FY2032 成長，Analogy）——Product 營收與 Billings 季度走勢；(4) 核心 non-GAAP 營業利益率與 SBC 占營收——2026 Q3 實績 non-GAAP 營業利益率 "&TEXT(h_q326_ngebit/h_q326_rev,"0.0%%")&"（TTM "&TEXT(h_ttm_ngebit/h_ttm_rev,"0.0%%")&"，模型 FY2027 "&TEXT(PL!F%d,"0.0%%")&"），SBC 占營收 "&TEXT(h_q326_sbc/h_q326_rev,"0.0%%")&"（TTM "&TEXT(h_ttm_sbc/h_ttm_rev,"0.0%%")&"）。"' % R["ngm"],
              "公司指標與模型參數的差異：Billings 與公司定義的自由現金流為公司自訂非 GAAP 指標（Interested-party）；模型 FCF 為營業現金流減資本支出（FY2024–FY2025 歷史列取公司定義）。",
              '="未找到／未查（缺口摘要；細項見 software_ai/fortinet/README.md 的「未找到／未查」節與 In／Recon 的「未找到」標示）：同業前瞻本益比未更新（價格日 2026-11-13 至 11-25，逾期）；2026-09-30 流通 PSU 數；2026 年前九個月逐項攤銷（non-GAAP 調節表只列單季；FY2026 攤銷列空白，GAAP 營業利益直接取實績）；FY2027 共識家數與範圍；Unified SASE 與總 ARR（公司未揭露）；token 量與代理任務量（公司未揭露）；併購營收貢獻。"']:
        ws.cell(r, 1, t); r += 1
    res = {"note": RW_REV["note"], "m1": RW_REV["m1"], "evs": RW_REV["evs"], "sbc": RW_REV["sbc"], "rev": RW_RC["rev"], "rev27": RW_RC["rev27"]}
    # G3 診斷（含觸發判斷）
    dx = ('="合理性關卡診斷（G3 第 3 條）：DCF 目標價 "&' + tx(v("tpdcf"), "0") + '&" 美元為現價的 "&TEXT(' + v("tpdcf") + '/' + v("px") + ',"0%")&"，企業價值（情境 B）"&TEXT(' + v("d_ev", "C") + ',"#,##0")&" 百萬美元，評等"&' + v("vrate") + '&"；FY2026 營收模型對指引中點 "&TEXT(Recon!B{rev}/AVERAGE(Recon!C{rev},Recon!D{rev})-1,"+0.0%;-0.0%")&"、Non-GAAP 營業利益率對指引中點 "&TEXT(Recon!B{nm}/AVERAGE(Recon!C{nm},Recon!D{nm})-1,"+0.0%;-0.0%")&"。"&IF(OR(' + v("tpdcf") + '<0.25*' + v("px") + ',' + v("tpdcf") + '>4*' + v("px") + ',' + v("d_ev", "C") + '<0,' + v("vrate") + '="強力買進",' + v("vrate") + '="強力放空",ABS(Recon!B{rev}/AVERAGE(Recon!C{rev},Recon!D{rev})-1)>0.1,ABS(Recon!B{nm}/AVERAGE(Recon!C{nm},Recon!D{nm})-1)>0.1),"觸發診斷，原因與判斷見 README.md 的 G3 診斷節。","未觸發：DCF 在現價的 25% 與 4 倍之間、企業價值為正、評等不是強力買進或強力放空、FY2026 營收與利益率與指引差距在 10% 內。")')
    ws.cell(rows["dx"], 1, dx)
    res.update({"nm": RW_RC["nm"]})
    for rr in range(1, r + 1):
        c = ws.cell(rr, 1)
        if isinstance(c.value, str) and ("{" in c.value or "RELDIV" in c.value):
            t = re.sub(r"\{(\w+)\}", lambda m: str(res[m.group(1)]), c.value)
            t = t.replace("RELDIV", "rel_div_v")
            c.value = t
    ws.column_dimensions["A"].width = 160
    ws._rows = rows


def sources(ws):
    ws["A1"] = "Sources — 出處清單（逐列紀錄見 data/facts_fortinet.csv）"
    r = 3
    for k, v in SRC.items():
        ws.cell(r, 1, k); ws.cell(r, 2, v); r += 1
    for t in ["WebSearch／WebFetch 擷取日 2026-11-27 至 2026-11-29（RelHist 與同業 P/S 為共用庫產物）；v0.2 起：現價、rf、同業 P/S 讀 software_ai/data/（closes_" + PX.DATE + ".csv、market_params_" + PX.DATE + ".json、" + PSFILE + "）；財報實績查核：SEC EDGAR submissions API（data.sec.gov/submissions/CIK0001262039.json）擷取日 2026-12-03，2026-10-28 的 8-K（Item 2.02）與 2026-10-30 的 10-Q（季度截至 2026-09-30）之後無 10-Q、10-K 或 Item 2.02 8-K；2026-12-24 再查同一清單，仍無新申報", "software_ai/fortinet/data/tokenomics_snapshot_v22.0.json（Tokenomics v22.0，唯讀快照）"]:
        ws.cell(r, 2, t); r += 1
    ws.column_dimensions["B"].width = 160


# ====================================================================== 重算與主流程
def recalc(paths, outdir):
    os.makedirs(outdir, exist_ok=True)
    prof = os.environ.get("SWAI_LO_PROFILE") or os.path.join(SCR, "lo_profile")  # 多個代理同時建置時由環境變數指定各自的 LibreOffice 設定檔路徑
    for i in range(0, len(paths), 25):
        batch = paths[i:i + 25]
        subprocess.run(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outdir] + batch,
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), timeout=900)

def read_out(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    v = wb["Val"]; lab = {str(v.cell(r, 1).value): r for r in range(1, v.max_row + 1) if v.cell(r, 1).value}
    g = lambda s: v.cell(lab[s], 2).value
    out = {"tp": g("加權目標價（DCF 與 Comparable 加權）"), "dcf": g("DCF 目標價（三情境加權）"), "cmp": g("Comparable 目標價（同業 P/S 法，三情境加權）")}
    return out, wb

def input_hash():
    h = hashlib.sha256()
    for it in IN:
        h.update(repr(it).encode("utf-8"))
    h.update(TK["source"]["commit"].encode()); h.update(json.dumps(RELG, sort_keys=True).encode()); h.update(json.dumps(PSG, sort_keys=True).encode())
    return h.hexdigest()[:10]

def main():
    os.makedirs(SCR, exist_ok=True)
    bid = f"v{VER}-{input_hash()}"
    wd = os.path.join(SCR, "run"); shutil.rmtree(wd, ignore_errors=True); os.makedirs(wd)
    base = build(build_id=bid); bp = os.path.join(wd, "base.xlsx"); base.save(bp)
    cases = make_cases()
    paths = [bp]; idx = []
    if "--no-sens" not in sys.argv:
        for i, (label, key, setting, lo, hi) in enumerate(cases):
            for side, ov in (("low", lo), ("high", hi)):
                if ov:
                    p = os.path.join(wd, f"c{i:03d}_{side}.xlsx"); build(ov=ov, build_id=bid).save(p); paths.append(p); idx.append((i, side, p))
    recalc(paths, os.path.join(wd, "out"))
    bout, bwb = read_out(os.path.join(wd, "out", "base.xlsx"))
    fp = bwb["Sens"]["D6"].value
    print("基準：", bout, "fp", fp)
    if STEP:
        print("STEP", STEP, json.dumps(bout)); return
    sens = {"base": bout, "cases": [dict() for _ in cases]}
    for i, side, p in idx:
        o, _ = read_out(os.path.join(wd, "out", os.path.basename(p))); sens["cases"][i][side] = o
    final = build(sens=sens, fp=fp, rec_tp=bout["tp"], build_id=bid)
    fr = os.path.join(wd, OUTNAME); final.save(fr)
    recalc([fr], os.path.join(wd, "fin"))
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    for old in glob.glob(os.path.join(HERE, "dist", "*.xlsx")):   # 舊版成品（含新版號以外者）已由人工移到 dist/_待刪除/（git 原始版）；這裡只清頂層
        if os.path.basename(old) != OUTNAME: os.remove(old)
    shutil.copy(os.path.join(wd, "fin", OUTNAME), os.path.join(HERE, "dist", OUTNAME))
    json.dump(sens, open(os.path.join(HERE, "data", f"sens_v{VER.replace('.', '')}_{VDATE}.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("完成", OUTNAME)

if __name__ == "__main__":
    main()
