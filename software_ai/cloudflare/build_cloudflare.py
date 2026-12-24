#!/usr/bin/env python3
"""Cloudflare（NET）個股模型 v0.5：命題（原型 P 按防護範圍計價；開發者平台與代理流量用量部分比照原型 U）＋營收線 → 損益表 → FCFF DCF／同業 P/S。
用法：python3 software_ai/cloudflare/build_cloudflare.py [--no-sens]
  1. 建基準檔並以 LibreOffice 重算；2. 逐案整本重算（Sens）；3. 寫成品 dist/<日期>_Cloudflare個股模型_v0.5.xlsx 並重算。
需要：python3＋openpyxl、LibreOffice（soffice）。暫存檔在系統暫存資料夾下的 scratch/cloudflare（或環境變數 WD）。
樣板：software_ai/paloalto/build_paloalto.py（原型 P）；會計年度＝曆年，評價日 2026-09-30（最近一期法定資產負債表），FY2026 為「9 個月實績＋Q4 預測」。"""
import copy, datetime, glob, hashlib, json, os, re, shutil, subprocess, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as CL
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
SCR = os.environ.get("WD") or os.path.join(__import__("tempfile").gettempdir(), "scratch", "cloudflare")
VER, VDATE = "0.5", "20261224"
RELJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", "cloudflare.json"), encoding="utf-8"))
RELG = RELJ["groups"]["all"] if "groups" in RELJ else RELJ
# 市場輸入（工作單 G14 第 1 節）：現價、rf 讀 tools/px.py（data/px/closes_<日期>.csv、data/market_params_<日期>.json）；同業 P/S 讀 peer_ps_<日期>_cloudflare.json；不寫死數值
import importlib.util as _ilu
_px_spec = _ilu.spec_from_file_location("swai_px", os.path.join(ROOT, "software_ai", "data", "tools", "px.py")); PX = _ilu.module_from_spec(_px_spec); _px_spec.loader.exec_module(PX)
PXD = PX.DATE                                                        # 例 20261202
PXISO = f"{PXD[:4]}-{PXD[4:6]}-{PXD[6:]}"
PSJ = json.load(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "out", f"peer_ps_{PXD}_cloudflare.json"), encoding="utf-8"))
PSG = PSJ["companies"]["cloudflare"]["groups"]["all"]
# 同業法口徑（2026-12-24，v0.5）：Zscaler 已宣布被 CrowdStrike 收購，移出同業並重算歷史；成長比兩邊都用目標日往前四季；係數夾在自身近 20 季範圍
PSG_OLD, RELG_OLD = PSG, RELG                                        # 前一版口徑（七家、過去四季成長比），只供影響拆解與敏感度
_rts = _ilu.spec_from_file_location("rel_target", os.path.join(ROOT, "software_ai", "data", "tools", "rel_target.py")); _RT = _ilu.module_from_spec(_rts); _rts.loader.exec_module(_RT)
RELG = _RT.get("cloudflare", PXD)
PSG = {**PSG, "peers": {"ZS": PSG["peers"]["ZS"], **RELG["peer_ps"]}, "peer_median_ps": RELG["peer_median_ps"], "db_last_quarter": {**RELG["db_last_quarter"], "n_peers": RELG["ps_series"][-1]["n_peers"]}, "n_peers": 6}
PXC = PX.close("NET"); RFU = PX.rf("US")
import csv as _csv0
PEER_DATE0 = {r["代號"]: r["價格日"] for r in _csv0.DictReader(open(os.path.join(ROOT, "software_ai", "data", "relmult_hist", "peer_ps.d", PXD, "cloudflare.csv"), encoding="utf-8-sig"))}
OUTNAME = f"{VDATE}_Cloudflare個股模型_v{VER}.xlsx"
PXDATE = datetime.datetime.strptime(PXC["date"], "%Y-%m-%d"); RFDATE = datetime.datetime.strptime(RFU["date"], "%Y-%m-%d")
TKJ = os.path.join(HERE, "data", "tokenomics_snapshot_v22.6.json")
TK = json.load(open(TKJ, encoding="utf-8"))
D = datetime.datetime
BLUE = Font(color="0000FF"); BOLD = Font(bold=True); GREY = Font(color="666666")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
YEARS = list(range(2024, 2033)); COLS = {y: CL(3 + i) for i, y in enumerate(YEARS)}   # C..K（E＝FY2026E）
HC = {2021: "D", 2022: "E", 2023: "F", 2024: "G", 2025: "H"}                        # Hist 欄
PEERS = [("zs", "ZS", "Zscaler"), ("crwd", "CRWD", "CrowdStrike"), ("panw", "PANW", "Palo Alto Networks"), ("ftnt", "FTNT", "Fortinet"), ("okta", "OKTA", "Okta"), ("ddog", "DDOG", "Datadog"), ("s", "S", "SentinelOne")]
CPEERS = [x for x in PEERS if x[0] != "zs"]                          # 計入同業中位的六家（Zscaler 只列對照）
SRC = {  # 出處縮寫
    "K25": "Cloudflare 10-K FY2025（2026-02）https://www.sec.gov/Archives/edgar/data/1477333/000147733326000016/cloud-20251231.htm",
    "R25Q4": "Cloudflare 8-K 附件 99.1 Q4 與 FY2025 新聞稿（2026-02-10）https://cloudflare.net/files/doc_financials/2025/q4/Q4-25-Exhibit-99-1_FINAL.pdf",
    "R23Q4": "Cloudflare 8-K 附件 99.1 Q4 與 FY2023 新聞稿（2024-02-08）https://www.sec.gov/Archives/edgar/data/1477333/000147733324000004/q423exhibit991.htm",
    "R21Q4": "Cloudflare 8-K 附件 99.1 Q4 與 FY2021 新聞稿（2022-02）https://www.sec.gov/Archives/edgar/data/1477333/000119312522034540/d243920dex991.htm",
    "R26Q3": "Cloudflare 8-K 附件 99.1 Q3 2026 新聞稿（2026-11-05）https://www.sec.gov/Archives/edgar/data/0001477333/000147733326000060/q326exhibit991.htm",
    "R26Q2": "Cloudflare 8-K 附件 99.1 Q2 2026 新聞稿（2026-08-06）https://www.sec.gov/Archives/edgar/data/0001477333/000147733326000053/q226exhibit991.htm",
    "Q26Q3": "Cloudflare 10-Q（季度截至 2026-09-30）https://www.sec.gov/Archives/edgar/data/0001477333/000147733326000061/cloud-20260930.htm",
    "TR1Q": "Cloudflare Q1 2026 財報電話會議逐字稿（2026-05-07）https://cloudflare.net/files/doc_financials/2026/q1/CORRECTED-TRANSCRIPT-Cloudflare-Inc-NET-US-Q1-2026-Earnings-Call-7-May-2026-5-00-PM-ET.pdf",
    "ID26": "Cloudflare Investor Day 2026 簡報（Master Deck，2026-06）https://cloudflare.net/files/doc_downloads/Presentations/2026/06/15/Master-Deck-2026-Investor-Day-FINAL.pdf",
    "SAAS": "SaaStr 2026-10 文章（Q2 2026 逐字稿摘要；二手）https://saastr.com/5-interesting-learnings-from-cloudflare-at-2-8-billion-in-revenue-36-growth-a-20-layoff-and-a-stock-at-50x-revenue",
    "PX": f"software_ai/data/px/closes_{PXD}.csv 代號 NET（{PXC['date']} 收盤 {PXC['close']:.2f}；{PXC['source']}）；以 software_ai/data/tools/px.py 讀取",
    "STAT": "StockAnalysis.com NET 統計頁 https://stockanalysis.com/stocks/net/statistics/（2026-11-13 收盤；頁面更新 2026-11-14）",
    "YF": "Yahoo Finance NET 統計頁 https://finance.yahoo.com/quote/NET/key-statistics/（頁面日期未標；頁內報價日為 10 月中、年份未標）",
    "FC": "StockAnalysis.com NET 預測頁（S&P Global）https://stockanalysis.com/stocks/net/forecast/（頁面更新 2026-10-22）",
    "SWS": "Simply Wall St 經 Webull 轉載（2026-11-09）https://www.webull.com/news/15893415939731456",
    "UE": "software_ai/unit_economics/build_unit_economics.py 的 P、U 原型輸入（Assumed 區間；變數名稱一致）",
    "K8D": "Cloudflare 8-K（2026-12-14 申報，2026-12-10 簽約）https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0001477333&type=8-K；Item 1.01、8.01",
    "PD14": "Cloudflare 2026-12-14 投資人簡報 https://cloudflare.net/files/content_files/Cloudflare-Presentation_12-14-2026.pdf 與說明會逐字稿 https://stockanalysis.com/stocks/net/transcripts/837534-status-update/",
    "BN14": "Bernstein 2026-12 報告摘要 https://longbridge.com/news/308938195（二手）",
    "MK": f"software_ai/data/market_params_{PXD}.json（G14 全批統一無風險利率；px.rf('US')）",
}
INC_CO = "公司自訂指標或指引，有對資本市場溝通的動機"
INC_SELL = "賣方預估或目標價，與公司有承銷、研究業務往來"
INC_DATA = "資料商共識取自賣方預估"
INC_2ND = "二手摘要，原文未逐字核對"

# ====================================================================== 輸入清單
# (key, 項目, 單位, 低, 基準, 高, 標記, 來源, 說明, 來源誘因, 格式)
IN = []
def sec(t): IN.append(("sec", t))
# 2026-12-12：寫死的輸入改由 data/inputs/in.csv 擁有（規則檔《範圍_AI供應鏈》第 28 條；tools/textdb/textdb_inputs.py）
import os as _tdb_os, sys as _tdb_sys; _tdb_sys.path.insert(0, _tdb_os.path.join(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.dirname(_tdb_os.path.abspath(__file__)))), "tools", "textdb")); import textdb_inputs as _tdb
def inp(key, item, unit, lo, base, hi, tag, src, note="", inc="", fmt="0.00"):
    IN.append(_tdb.own_row((key, item, unit, lo, base, hi, tag, src, note, inc, fmt), __file__, has_src2=False))
PCT, PCT1, N0, N2 = "0.0%", "0.00%", "#,##0", "#,##0.00"
RF = RFU

sec("A. 日期、現價、股數與資產負債（評價日＝2026-09-30，最近一期法定資產負債表；FY2026＝9 個月實績＋Q4 預測）")
inp("data_date", "資料截止日（本版最晚一筆輸入）", "日期", None, D(2026, 12, 23), None, "Derived", "CPU 運算合約的 8-K、簡報與逐字稿（2026-12-14），券商摘要擷取於 2026-12-23；同業 P/S 檔 peer_ps.d/20261202/cloudflare.csv 擷取日 2026-12-03；其餘研究包輸入截止 2026-11-29（data/facts_cloudflare.csv）", "README 首列分列資料截止日、成品日、股價基準日（原則第 10 節第 41 條）", "", "yyyy-mm-dd")
inp("px_date", "股價基準日（現價日）", "日期", None, PXDATE, None, "Verified", SRC["PX"], "讀 data/px/closes_<日期>.csv 的價格日（G14 第 1 節，不得寫死）；目標時點＝本值加 12 個月（第 26 條）", "", "yyyy-mm-dd")
inp("val_date", "評價日（最近一期法定資產負債表日）", "日期", None, D(2026, 9, 30), None, "Verified", SRC["Q26Q3"] + "；資產負債表", "FY2026 Q4（2026-10-01 起）單獨一欄（DCF 標準規格第 1 節）", "", "yyyy-mm-dd")
inp("tp_date", "目標時點＝EDATE(股價基準日, 12)", "日期", None, "=EDATE(px_date,12)", None, "Derived", "公式", "折現期間自評價日起、持有期間自現價日起，Val 頁並列", "", "yyyy-mm-dd")
inp("px", f"現價（{PXC['date']} 收盤）", "US$", None, PXC["close"], None, "Verified", SRC["PX"], "Yahoo Finance 日線收盤（未還原股利）；讀 data/px/closes_<日期>.csv，由 tools/px.py 提供（G14 第 1 節）；單一來源（前一版 11-27 為兩來源）", "", N2)
inp("sh_out", "流通股數（Class A 325.094＋Class B 33.298；2026-10-22，10-Q 封面）", "百萬股", None, "=325.094+33.298", None, "Verified", SRC["Q26Q3"] + "；封面", "兩類股，每股經濟權利相同；StatistA 統計頁 358.39 與此相符", "", "#,##0.000")
inp("rsu", "未歸屬 RSU（不含績效條件與市值條件 PSU；全額計入 DCF 股數）", "百萬股", None, "=8.614-0.102-0.350", None, "Verified", SRC["Q26Q3"] + "；Note 9 準備股表「Outstanding unsettled RSUs and PSUs」8,614 千股（2026-09-30）；Note 10：績效條件 PSU 102,310 股、共同創辦人市值條件 PSU 350,220 股（2025 年第一季授予數；10-Q 沒有另列 9 月 30 日仍流通的股數，所以扣除量是上限）", "10-Q 準備股表期末 8.614 扣績效條件 PSU 0.102 與市值條件 PSU 0.350＝8.162；v0.3 沒有扣市值條件 PSU（8.512）", "", "#,##0.000")
inp("psu", "績效條件 PSU（基準不計；Sens 高案全額計入）", "百萬股", 0.0, 0.0, 0.102, "Verified", SRC["Q26Q3"] + "；Note 10：「102,310 outstanding PSUs with performance conditions」（2026-09-30）", "G12 第 1 條：績效型股票獎酬不進基準股數；10-Q 稱 Q3 判定績效條件很可能達成，但無達標機率量測，只放 Sens", "", "#,##0.000")
inp("opt_n", "選擇權在外股數（不含績效選擇權；2026-09-30）", "百萬股", None, "=4.320-2.4", None, "Derived", SRC["Q26Q3"] + "；Note 9 準備股表「Stock options issued and outstanding」4,320 千股（2026-09-30；2025-12-31 為 5,661）；Note 10：績效選擇權約 2.4 百萬", "9-30 期末總數 4.320 扣績效選擇權約 2.4＝1.920（10-Q 未明說 4.320 含績效選擇權；10-K 2025-12-31 的 5.661 含約 2.5，故視為含）。庫藏股法，價格取現價。績效選擇權只放 Sens（opt_perf 列）", "", "#,##0.000")
inp("opt_perf", "績效選擇權（基準不計；Sens 高案計入）", "百萬股", 0.0, 0.0, 2.4, "Verified", SRC["Q26Q3"] + "；Note 10：「approximately 2.4 million outstanding Performance Options」（2026-09-30）", "G12 第 1 條：績效型獎酬不進基準股數；行使價用 opt_k（績效選擇權單獨行使價未揭露）", "", "#,##0.000")
inp("opt_k", "選擇權加權平均行使價", "US$", None, 31.56, None, "Verified", SRC["K25"] + "；Note 股票薪酬（2025-12-31）", "2026-09-30 行使價未揭露（10-Q 未列，未找到）：保留 2025-12-31 值 31.56；選擇權淨股數只占 1% 以內，影響小", "", N2)
inp("cash_0", "現金與可供出售證券（2026-09-30）", "US$M", None, "=h_q326_cash+h_q326_afs", None, "Derived", SRC["R26Q3"] + "；資產負債表 1,969.500＋3,159.193", "不含受限現金 12.2", "", N0)
inp("debt_p", "可轉換票據本金（2030 年票 2,000＋2031 年票 2,500；零息）", "US$M", None, "=h_q326_cv30+h_q326_cv31", None, "Verified", SRC["Q26Q3"] + "；可轉換票據附註", "債務只計本金（營業租賃 265.6 不計）；2030 票換股價約 247.67（價內），capped call 上限 469.73 高於現價，換股價值超額部分由 capped call 抵銷，故不計股數、不計 capped call 資產價值（下緣）；2031 票換股價 496.94（價外）。10-Q Note 6：全部是營業租賃，沒有融資租賃", "", N0)
inp("sh_q3", "FY2026 Q3 非 GAAP 稀釋加權股數（期末水準）", "百萬股", None, "=h_q326_ngsh", None, "Interested-party", SRC["R26Q3"] + "；調節表", "預測股數起點；非 GAAP 稀釋股數為公司自訂口徑", INC_CO, "#,##0.000")

sec("B. 折現率與終值")
inp("rf", "無風險利率（10 年美債）", "%", None, RF["value"], None, RF["tag"], RF["source"] + "；第二來源 " + RF["second_source"][:160], "G14 全批統一值（data/market_params_<日期>.json；px.rf('US')）：" + RF["note"][:120], "", PCT1)
inp("rf_date", "無風險利率基準日", "日期", None, RFDATE, None, "Verified", "data/market_params_<日期>.json 的 rf.US.date", "供逾期天數公式使用", "", "yyyy-mm-dd")
inp("beta", "β（Blume 調整後兩來源中位數）", "x", "=0.67*1.37+0.33", "=MEDIAN(0.67*1.37+0.33,0.67*1.64+0.33)", "=0.67*1.64+0.33", "Derived", SRC["STAT"] + "原始 1.37；" + SRC["YF"] + "原始 1.64", "低／高＝兩來源各自的 Blume 調整值；Yahoo 頁報價日為 10 月中，未標年份", "", "0.000")
inp("erp", "股權風險溢酬", "%", 0.04, 0.05, 0.06, "Assumed", "DCF 標準規格第 2 節（預設 5%，區間 4–6%）", "", "", PCT)
inp("kd_sp", "稅前債務成本利差（高於 rf）", "%", None, 0.025, None, "Derived", SRC["Q26Q3"] + "；循環信用額度利差 1.75%–2.50%（取上緣）", "零息可轉債無票面利率，以循環信用額度利差上緣為同等信用的直債利差；債務占資本約 4%，影響極小", "", PCT1)
inp("g", "永續成長率", "%", 0.02, 0.03, 0.04, "Assumed", "DCF 標準規格第 3 節（預設 3%，區間 2–4%）", "", "", PCT)
inp("wacc_adj", "WACC 加減（Sens 用）", "%", -0.01, 0, 0.01, "Assumed", "DCF 標準規格第 4 節：WACC ±1pt", "基準 0", "", PCT)
inp("ronic_x", "RONIC 高於 WACC 的幅度", "%", None, 0, 0.05, "Assumed", "DCF 標準規格第 3 節：RONIC 預設＝WACC", "基準 0（新投資價值中性）", "", PCT)
inp("tv_alt", "終值改用 FCFF×(1＋g) 的替代法（0＝NOPAT 法）", "開關", None, 0, 1, "Assumed", "DCF 標準規格第 4 節", "", "", "0")
inp("tv_mid", "終值折現年數慣例（0＝永續價值視為最後一個預測年度年底的價值，折現年數＝評價日到該年度年底；1＝最後一年期中，即 v0.2 以前的慣例）", "0／1", 0, 0, 1, "Assumed", "工作單 G14 第 2 條第 3 點：與共用工具 tools/fcff_dcf.py 一致；明確期與延伸期各年現金流仍以期中折現", "量測（見 README）：v0.2 終值折現年數 5.75（ext_on＝1 為 10.75），評價日 2026-09-30 到最後一個預測年度年底 FY2032 為 6.25 年（FY2037 為 11.25 年）；兩者不同，故改。撤回方式：本列基準改 1，或 Sens『tv_mid 高』案", "", "0")
inp("ev_floor", "情境 DCF 企業價值下限 0（1＝加權用每股價值以 MAX(0, EV) 計；0＝撤回，用原始讀數）", "0／1", 0, 1, None, "Assumed", "工作單 G9 第 1 條（企業價值為負的情境不以負值拉低加權）；比照 software_ai/crowdstrike/ 的 ev_floor 與 software_ai/zscaler/；第二批獨立核對必修（2026-11-29）", "三情境企業價值皆為負；下限在企業價值層（不是每股層）；原始 EV 與原始每股價值照列在 PL、Val 頁；撤回方式：本列基準改 0，或 Sens『ev_floor 低』案", "", "0")
inp("ext_on", "是否設延伸期 FY2033–FY2037（1＝設；0＝撤回，終值接 FY2032 年底，即 v0.1 口徑）", "0／1", 0, 1, None, "Assumed", "工作單 G13b 第 1.1 條（專案負責人 2026-12-02 決定，G13 第 4 條：沒有延伸期的模型複製時加延伸期，與 CrowdStrike v0.2.3 同構）", "理由：FY2032 營收年增（情境 B）仍高於 10%，終值直接接在 FY2032 年底，不符合延伸期採用的理由（營收年增降到永續成長率才接永續價值）；撤回方式：本列基準改 0，或 Sens『ext_on 低』案（讀數與 v0.1 完全相同）", "", "0")
inp("sbc_term", "延伸期終點（FY2037）與終值期股票薪酬（現金流量表口徑，不含雇主薪資稅）占營收", "%", 0.08, 0.115, 0.15, "Analogy", "G13（專案負責人 2026-12-02）：區間 8%–15% 由專案負責人指定。區間依據 2 家（Adobe、HubSpot；本 repo 模型 Hist 頁，現金流量表口徑、不含雇主薪資稅，與本項同口徑，G14 起不再另調）：Adobe FY2023–FY2025 為 8.9%、8.5%、8.2%，近四季 8.0%；HubSpot FY2023–FY2025 為 19.9%、19.2%、16.9%，近四季 14.0%（三年降約 6 個百分點，支持「占比隨成熟下降」，但 FY2025 仍高於區間上緣 15%）。另有資安次產業對照 2 家（repo 量測報告 software_ai/docs/reports/20261202_股票薪酬占營收量測/sbc_scan.md；口徑各自標明，不是區間依據）：Fortinet［成熟：最近年度營收年增 14.2%、GAAP 營業利益為正］FY2022–FY2025 為 5.0%、4.7%、4.4%、4.1%，TTM 3.9%，non-GAAP 調節項口徑、不另列雇主稅，低於區間下緣 8%；Palo Alto［仍成長：FY2026 營收年增 24.5%］FY2024–FY2026 為 14.5%、15.0%、14.9%，TTM 15.6%，SBC-related charges 口徑含雇主稅，落在上緣 15% 附近（口徑與本項不同，只作對照）。基準取區間中點 11.5%（區間類比，不是點估計；低／高＝8%／15% 見 Sens）", "FY2033–FY2037 由 FY2032 占比線性收斂到本值，終值期沿用。理由：營收年增降到永續成長率的成熟公司仍發放約六分之一以上營收的股票薪酬並接近零或負的 GAAP 利益，不是自洽的終值狀態。反面證據（本模型 Hist 頁，現金流量表口徑）：本公司 FY2021–FY2025 占比見 Hist 頁「股票薪酬（現金流量表口徑）占營收」列（FY2022 起沒有明顯下降，約 20–21%）；明確期 sbc_dn 的依據是 9M 對 9M 兩點（調節項口徑 2026 年 20.9% 對 2025 年 23.0%）；情境 B 的 FY2032 占比完全來自 sbc_dn 的假設。G14 起本項與歷史列、明確期預測列同為現金流量表口徑；前一版（v0.2）本項被當作含雇主稅（FY2032 占比含雇主稅），與區間依據的口徑不一致。收斂只有同業類比、沒有公司自身證據，故保留 ext_on、sbc_conv 開關與 Sens 案。另一項假設（Assumed）：SBC 降下來的部分全數變成 GAAP 營業利益，即 non-GAAP 營業利益率鎖在 FY2032 水準、沒有改發現金薪酬；改發現金的比例見 sbc_cash（Sens 有 50% 案）", "", PCT)
inp("sbc_conv", "延伸期 SBC 占營收是否向 sbc_term 收斂（1＝收斂；0＝撤回，維持 FY2032 占比，只加延伸期）", "0／1", 0, 1, None, "Assumed", "G13（專案負責人 2026-12-02）：預設收斂、可撤回", "只影響 FY2033 起的 GAAP 營業利益與終值；明確期（FY2027–FY2032）不變；ext_on＝1 且本列＝0 即「只加延伸期、不收斂」讀數", "", "0")
inp("sbc_cash", "延伸期 SBC 占比下降部分改發現金薪酬的比例（0＝全數變成 GAAP 營業利益；1＝全數改發現金，利益率不變）", "比例", 0, 0, 0.5, "Assumed", "G13 獨立核對補充（2026-12-02）：基準 0 沒有證據；高值 0.5 只作敏感度", "可證偽指標：non-GAAP 營業利益率是否隨 SBC 占比下降而下降", "", "0.00")
inp("ptax", "雇主薪資稅占營收（隨股票薪酬發放的雇主負擔稅；現金費用，Non-GAAP 營業利益已排除這筆，在 Non-GAAP 之外扣除，不屬股票薪酬）", "%", 0.0104, "=(h_sbc_25-h_sbcc_25)/h_rev_25", 0.025, "Derived", "Hist 頁：公司調節項股票薪酬（含雇主稅）減現金流量表股票薪酬，FY2025 為 489.938−451.454＝38.484，占營收 1.78%（FY2022–FY2025 為 1.5%、1.0%、1.1%、1.8%；FY2021 IPO 年 4.1%）；高案 2.5% 為 Assumed", "G14 第 2 條第 6 點：股票薪酬占營收一律現金流量表口徑（不含雇主薪資稅）。基準取最近完整年度 FY2025（TTM 受 2026-05 重組列的股票薪酬干擾，不用）；本列只決定含雇主稅總額如何拆成「股票薪酬」與「雇主稅」，明確期總額不變（GAAP 損益鏈與公司調節項一致）；延伸期與終值期，股票薪酬收斂到 sbc_term（現金流量表口徑），雇主稅維持占營收 ptax，所以終值期含雇主稅合計＝sbc_term＋ptax。撤回方式：本列改 0 回到前一版口徑（sbc_term 視為含雇主稅）", "", PCT1)
inp("ext_cx", "延伸期資本支出占營收是否走到終值隱含再投資水準（1＝是；0＝維持 FY2032 比率）", "0／1", 0, 1, None, "Assumed", "工作單 G13b 第 1.1、1.2 條第 5 點（2026-12-02 定稿，取代同日第一版「收斂到折舊占營收」）；依據：個股 DCF 標準規格第 1 節（延伸期收斂法要寫明）與第 3 節永續價值公式", "第 k 年資本支出占營收＝c32 ＋ ext_cx ×（c37 − c32）× k ÷ 5（可升可降）；c37＝d32 ＋ w37 ＋（g ÷ RONIC）× MAX(0, NOPAT37) ÷ 營收37，d32＝FY2032 折舊占營收，w37＝FY2037 營運資金淨流入占營收。即 FY2037 的 FCFF＝NOPAT ×（1 − g ÷ RONIC），與永續價值公式隱含的再投資率一致，FY2037 到終值年不再有斷點；c37 含 w37 的意思是 FY2037 的營運資金流入由資本支出抵銷（資本支出比折舊多出流入的部分），FCFF 才恰為 NOPAT ×（1 − g ÷ RONIC）。沿革：首輪維持 FY2032 比率（隱含新增投資報酬率只有約 2.6%）；第一版補充改收斂到折舊占營收，獨立核對指出那等於零淨再投資卻仍成長，與終值隱含再投資率接不上，偏樂觀。這是工程決定；ext_cx＝0 的讀數見 Sens 與 README 頁；撤回方式：本列基準改 0", "", "0")

sec("C. 命題模組 P（按防護範圍計價）：防護範圍訂閱營收＝受保護單位 × 每單位營收（變數名稱與 software_ai/unit_economics 一致；改讀 unit_economics 為原訂 v0.2、迄今未做）")
inp("us", "用量型營收占 FY2026E 合併營收", "比例", 0.08, 0.15, 0.30, "Assumed", "公司不拆分：10-K／10-Q 為單一營收列（SaaStr 引逐字稿：「Cloudflare doesn't break out Workers revenue」，二手）", "分不出來（資料性質），不是沒找到：只有 Investor Day 簡報「Developer ARR 2025 年 +137%」與 Q2 逐字稿「Workers 為成長最快的產品線」兩條側證，無占比；此值決定 P／U 兩個子列的規模，不影響 FY2026E 合併營收", "", PCT)
inp("P_mod", "每受保護單位模組數", "個", 2, 4, 7, "Assumed", SRC["UE"], "Cloudflare 不揭露受保護單位數與模組採用分布；只作比例尺（單位數由 FY2026E 防護範圍營收反推）", "", "0.0")
inp("P_px", "每模組每受保護單位年價", "US$/年", 8, 20, 40, "Assumed", SRC["UE"], "同上，只影響單位數與推論成本占比的尺度，不影響營收", "", N2)
inp("P_rho", "代理身分單價 ÷ AI 前單位單價", "x", 0.02, 0.10, 0.30, "Assumed", SRC["UE"], "代理身分以批量或用量計價，單價遠低於人類端點", "", "0.00")
inp("P_n26", "受保護代理身分數（每 1 個 AI 前單位）FY2026", "個", 0.02, 0.05, 0.15, "Assumed", SRC["UE"] + "；Q1 2026 逐字稿：每月「數千億」代理請求（Interested-party）", "只計被納入計價者；代理請求量不等於付費的受保護身分數", "", "0.00")
inp("P_m26", "模組加購（占 AI 前單位營收）FY2026", "%", 0.0, 0.02, 0.05, "Assumed", SRC["UE"], "", "", PCT)
inp("P_e26", "AI 原生競爭造成的價格侵蝕 FY2026", "%", 0.0, 0.01, 0.03, "Assumed", SRC["UE"], "", "", PCT)
inp("P_k26", "AI 資安分析次數（每單位每年）FY2026", "次/年", 1, 4, 10, "Assumed", SRC["UE"], "任務固定為 Tokenomics 任務 3「單代理（工具迴圈）」；Cloudflare 未揭露 token 量（未找到），G2 第 1 條無揭露可校準", "", N0)
inp("P_tier", "P 分析使用的模型層級（1 Luna／2 Terra／3 Sol）", "序號", 1, 2, 3, "Assumed", SRC["UE"], "快照只有 Luna、Terra、Sol 三層（無 Astra）；大量告警用中低層級", "", "0")
inp("n32_A", "情境 A：受保護代理身分數 FY2032", "個", None, 1.5, None, "Assumed", SRC["UE"] + "（P_n32 區間 0.20–3.00）", "樂觀：代理部署加速、身分安全被當作代理的必要閘門", "", "0.00")
inp("n32_B", "情境 B：受保護代理身分數 FY2032", "個", 0.2, 0.8, 1.5, "Assumed", SRC["UE"] + "（P_n32 基準）", "", "", "0.00")
inp("n32_C", "情境 C：受保護代理身分數 FY2032", "個", None, 0.2, None, "Assumed", SRC["UE"] + "（P_n32 下緣）", "保守：代理身分多由雲端與模型商內建、不另計價", "", "0.00")
inp("m32_A", "情境 A：模組加購 FY2032", "%", None, 0.18, None, "Assumed", SRC["UE"] + "（P_m32 區間 3–25%）", "樂觀：攻擊面擴大帶動平台化加購（單一費率卡下「全產品組合解鎖」，Q1 2026 逐字稿，Interested-party）", "", PCT)
inp("m32_B", "情境 B：模組加購 FY2032", "%", 0.03, 0.10, 0.18, "Assumed", SRC["UE"] + "（P_m32 基準）", "", "", PCT)
inp("m32_C", "情境 C：模組加購 FY2032", "%", None, 0.03, None, "Assumed", SRC["UE"] + "（P_m32 下緣）", "", "", PCT)
inp("e32_A", "情境 A：價格侵蝕 FY2032", "%", None, 0.02, None, "Assumed", SRC["UE"] + "（P_e32 區間 0–15%）", "樂觀：AI 原生新進者未取得價格影響力", "", PCT)
inp("e32_B", "情境 B：價格侵蝕 FY2032", "%", 0.02, 0.05, 0.12, "Assumed", SRC["UE"] + "（P_e32 基準）", "", "", PCT)
inp("e32_C", "情境 C：價格侵蝕 FY2032", "%", None, 0.12, None, "Assumed", SRC["UE"] + "（P_e32 上緣附近）", "保守：模型商與雲端大廠把基礎安全功能內建、拉低單價", "", PCT)
inp("k32_A", "情境 A：AI 資安分析次數 FY2032", "次/年", None, 100, None, "Assumed", SRC["UE"] + "（P_k32 區間 10–150）", "樂觀情境代理活動多，分析次數與推論成本同步較高", "", N0)
inp("k32_B", "情境 B：AI 資安分析次數 FY2032", "次/年", 15, 40, 100, "Assumed", SRC["UE"] + "（P_k32 基準）", "", "", N0)
inp("k32_C", "情境 C：AI 資安分析次數 FY2032", "次/年", None, 15, None, "Assumed", SRC["UE"] + "（P_k32 下緣）", "", "", N0)
inp("g_px", "模型 API 市場單價年變化｜待 AI供應鏈 登錄", "%/年", -0.50, -0.25, 0.0, "Assumed", SRC["UE"], "Tokenomics 契約無未來單價路徑名稱，依工作單以區間作敏感度", "", PCT)
inp("g_tok", "每任務 token 數年變化", "%/年", 0.0, 0.20, 0.50, "Assumed", SRC["UE"], "代理迴圈加長、思考加深", "", PCT)
inp("ovh", "實際工作負載 token ÷ Tokenomics 參考工作負載", "x", 1.0, 3.0, 8.0, "Analogy", SRC["UE"], "重試、驗證、長上下文；類比證據見 unit_economics README", "", "0.0")

sec("D. 命題模組 U（按用量計價：開發者平台 Workers／AI 推論與代理流量；比照原型 U，變數名稱與 unit_economics 一致）")
inp("U_w26", "代理工作負載乘數（占 AI 前用量）FY2026", "比例", 0.01, 0.04, 0.08, "Assumed", SRC["UE"] + "；Q1 2026 逐字稿：Cloudflare 自身 AI 用量三個月增 600%、代理請求每月數千億（Interested-party，非計價用量）", "同 unit_economics U_w26 區間；Cloudflare 自家 GPU 上跑的 Workers AI 與 Dynamic Workers 用量無占比揭露", "", PCT)
inp("U_e26", "工作負載被替代 FY2026", "比例", 0.00, 0.01, 0.03, "Assumed", SRC["UE"], "無量測", "", PCT)
inp("U_j26", "AI 功能呼叫數（每 1 美元 AI 前用量）FY2026", "次/$", 0.1, 0.5, 1.0, "Assumed", SRC["UE"], "任務固定為 Tokenomics 任務 2「推理聊天」；未揭露呼叫數", "", "0.00")
inp("U_j32", "AI 功能呼叫數 FY2032", "次/$", 1.0, 4.0, 10.0, "Assumed", SRC["UE"], "與 unit_economics 同值", "", "0.00")
inp("U_tier", "U 推論使用的模型層級（1 Luna／2 Terra／3 Sol）", "序號", 1, 2, 3, "Assumed", SRC["UE"], "Workers AI 多為開源中小模型；快照無 Astra", "", "0")
inp("gb_27", "核心用量基礎年增 FY2027（不含代理乘數）", "%", 0.20, 0.42, 0.55, "Assumed", "Developer ARR 2025 年 +137%（Investor Day 簡報投影片 167，Interested-party）；開發者人數 Q1 2026 超過 5.5M、Q2 7.4M（Q1 逐字稿；SaaStr 二手）", "FY2027 起線性收斂到 FY2032；不以指引校準", "", PCT)
inp("gb_32", "核心用量基礎年增 FY2032", "%", 0.08, 0.15, 0.22, "Assumed", "同上；無直接證據", "", "", PCT)
inp("w32_A", "情境 A：代理工作負載乘數 FY2032", "比例", None, 1.00, None, "Assumed", SRC["UE"] + "（U_w32 高案 90%）", "樂觀：非人類流量持續成長（公司稱 2026 年 5 月起非人類流量超過人類，Q2 逐字稿二手）並轉為付費用量", "", PCT)
inp("w32_B", "情境 B：代理工作負載乘數 FY2032", "比例", 0.25, 0.60, 1.00, "Assumed", SRC["UE"] + "（U_w32 基準 40%，上調：非人類流量已過半）", "", "", PCT)
inp("w32_C", "情境 C：代理工作負載乘數 FY2032", "比例", None, 0.25, None, "Assumed", SRC["UE"] + "（U_w32 區間低端）", "保守：代理流量多為免費方案或被封鎖、不轉為計價用量（封鎖惡意機器人流量不另收費，Q2 逐字稿二手）", "", PCT)
inp("ue32_A", "情境 A：工作負載被替代 FY2032", "比例", None, 0.04, None, "Assumed", SRC["UE"] + "（U_e32 區間 0–20%）", "", "", PCT)
inp("ue32_B", "情境 B：工作負載被替代 FY2032", "比例", 0.04, 0.08, 0.15, "Assumed", SRC["UE"] + "（U_e32 基準）", "", "", PCT)
inp("ue32_C", "情境 C：工作負載被替代 FY2032", "比例", None, 0.15, None, "Assumed", SRC["UE"] + "（U_e32 區間高端）", "保守：超大規模雲端對 GPU 利用率提升、價格戰", "", PCT)
inp("mk_A", "情境 A：AI 推論轉售加成（售價÷推論成本−1）", "比例", None, 0.50, None, "Assumed", SRC["UE"] + "（U_mk 區間 0–100%）", "Investor Day 簡報投影片 170：Workers 開發者平台產品「目前未針對毛利最佳化」（Interested-party）；加成無揭露", "", PCT)
inp("mk_B", "情境 B：AI 推論轉售加成", "比例", 0.10, 0.30, 0.50, "Assumed", SRC["UE"] + "（U_mk 基準）", "", "", PCT)
inp("mk_C", "情境 C：AI 推論轉售加成", "比例", None, 0.10, None, "Assumed", SRC["UE"] + "（U_mk 區間低端）", "", "", PCT)

sec("E. FY2026 Q4、營收線驅動、利潤、現金流與股數（基準＝最近實績為起點；費用率依歷史規模經濟延伸，低案全期持平；第 35 條與 G3 第 1 條）")
inp("rev_q4py", "FY2025 Q4 營收（去年同季，Q4 預測基期）", "US$M", None, 614.507, None, "Verified", SRC["R25Q4"] + "；Q4 2025 營收", "", "", N2)
inp("q4_g", "FY2026 Q4 營收年增（對 Q4 2025 的 614.507）", "%", 0.415, "=875.5/614.507-1", 0.45, "Interested-party", SRC["PD14"] + "；Q4 營收指引 875–876（2026-12-14 上調，原 845–846）", "季末前兩週的公司更新，取中點；公司稱大合約對 Q4 貢獻極小；最近兩季實績比指引上緣高 4.7%、6.2%，所以高案 45%。v0.3 用 Q2、Q3 年增平均 37%", INC_CO, PCT)
inp("nm_q4", "FY2026 Q4 非 GAAP 營業利益率（核心率）", "%", 0.20, "=186.5/875.5", 0.225, "Interested-party", SRC["PD14"] + "；Q4 非 GAAP 營業利益指引 186–187（原 156–157）", "取中點 ÷ 營收指引中點；v0.3 用 Q3 實績 17.5%", INC_CO, PCT)
inp("nm_st", "核心非 GAAP 營業利益率起點（FY2027 以後由此逐年改善）", "%", 0.165, "=(h_q326_ngebit+186.5)/(h_q326_rev+875.5)", 0.213, "Derived", SRC["R26Q3"] + "；Q3 實績 137.084÷782.513，加 Q4 指引 186.5÷875.5", "2026 年 5 月裁員約 20% 之後的兩季合計；上半年（裁員前）是 12.7%，放進起點會低估現況。低＝全年平均（v0.3 作法）、高＝Q4 單季", INC_CO, PCT)
inp("sbc_q4", "FY2026 Q4 股票薪酬（現金流量表口徑）占營收", "%", 0.182, "=h_q326_sbc/h_q326_rev-ptax", 0.222, "Derived", SRC["R26Q3"] + "；174.103÷782.513", "Q3 調節項股票薪酬（含雇主稅）174.103÷782.513 減雇主稅占營收 ptax（G14 口徑）；Q3 含重組相關股票薪酬 36.1 於重組列的一部分，見 10-Q；以最近一季為起點；Q4 含雇主稅合計不變（＝本列加 ptax）", "", PCT)
inp("rs_q4", "FY2026 Q4 重組與其他費用", "US$M", 0, 3.3, 11, "Assumed", SRC["Q26Q3"] + "；重組計畫預估總費用上限 165（現金 125、股票薪酬 35、其他 5），九個月已列 161.7", "基準＝上限 165 減已列 161.7；低案 0，高案＝Q3 單季水準 11.0", "", "0.0")
inp("otha_q4", "FY2026 Q4 其他非 GAAP 調節項（併購、法律、租賃減損）", "US$M", 0, 0, 10, "Assumed", SRC["R26Q3"] + "；九個月 14.2（法律準備 11.7、併購 2.5）", "事件型：基準 0", "", "0.0")
inp("gu_27", "受保護單位數年增 FY2027（防護範圍子列）", "%", 0.29, 0.32, 0.365, "Assumed", "公司自己的歷史：次年營收 ÷ 前一年 Q4 年化（×4）＝FY2024 1.15、FY2025 1.18、FY2026 1.22（Hist、財報）；本版取 1.18，核心營收 FY2027 約 41 億美元、年增約 38%。合計比率由公司數字推得（Derived）；32% 與用量基礎 42% 的分配公司不揭露，是 Assumed", "與 gb_27 一起設，使核心營收 ÷ Q4 年化落在 1.18；低 1.15、高 1.22。v0.3 的 26% 沒有依據，當時比率約 1.156；第四季基期上調後若不動會降到 1.12，低於公司三年內任何一年；FY2027 起線性收斂到 FY2032", "", PCT)
inp("gu_32", "受保護單位數年增 FY2032", "%", 0.05, 0.10, 0.14, "Assumed", "同上；無直接證據", "", "", PCT)
inp("tail_dist", "經銷夥伴流失（FY2028 一次性損失防護範圍單位比例）", "%", 0.0, 0.0, 0.10, "Assumed", SRC["K25"] + "；Item 1：通路夥伴部分協議可在 90 天通知後終止；SaaStr 引逐字稿夥伴占營收 31%（二手）", "事件型尾端風險（第 19 條）：基準 0，只作用於防護範圍子列", "", PCT)
inp("nm_adj", "核心非 GAAP 營業利益率起點調整（反向 DCF 解用；基準 0）", "pt", None, 0.0, None, "Assumed", "RevDCF 頁解此值", "只作為反向 DCF 的槓桿，不進 Sens", "", PCT1)
inp("nm_up", "核心非 GAAP 營業利益率每年改善", "pt/年", 0, 0.010, 0.020, "Analogy", "固定＋變動兩點迴歸（Recon 第 7 節）：9 個月 2026 對 2025 非 GAAP 營業費用＝固定部分＋變動部分×營收，隱含 FY2032 非 GAAP 營業利益率與模型比較見 Recon；歷史 FY2023 9.4%→FY2024 13.8%→FY2025 14.0%→TTM 14.5%（Hist）", "G3 第 1 條：仍在擴張期的公司費用率不凍結；低案＝全期持平（下緣）；Investor Day 長期模型 30%（Interested-party）只作對照，不入基準", INC_CO, PCT)
inp("sbc_pct", "股票薪酬（現金流量表口徑）占營收 TTM", "%", 0.162, "=h_ttm_sbc/h_ttm_rev-ptax", 0.222, "Derived", SRC["R26Q3"] + "；TTM＝FY2025−9M 2025＋9M 2026（調節項含雇主稅 TTM 減雇主稅占營收 ptax）", "DCF 以 NOPAT 扣股票薪酬、不加回；低／高＝前一版含雇主稅 18%／24% 各減 1.78 個百分點（總額區間不變）", "", PCT)
inp("sbc_dn", "股票薪酬占營收每年下降", "pt/年", 0, 0.007, 0.012, "Analogy", "兩點迴歸：股票薪酬＝固定＋變動×營收，9M 2026 對 9M 2025（Recon 第 7 節）；FY2022–FY2025 占營收 22.3%、22.2%、21.3%、22.6%（無趨勢），9M 2026 20.9%", "G3 第 1 條；兩點迴歸證據弱，FY2022–FY2025 無下降趨勢，基準取 0.7 並非保守值；低案＝全期持平（下緣）；Sens hist_reg 案與 nm_up 同取基準的 62%（對應 5 年迴歸延伸，Recon 7b）", "", PCT)
inp("amort_run", "收購無形資產年攤銷（年化最近一季）", "US$M", 20, "=4*h_q326_amort", 60, "Derived", SRC["R26Q3"] + "；Q3 2026 9.216×4", "受剩餘餘額限制（MIN）；後續併購攤銷未預測；終值年排除", "", N0)
inp("ysd", "現金與投資收益率（占平均餘額）", "%", 0.030, "=h_q326_intinc*4/AVERAGE(h_cashq2_26,cash_0)", 0.048, "Derived", SRC["R26Q3"] + "；Q3 2026 利息收入 45.363×4÷（2026-06-30 與 2026-09-30 現金與證券平均）", "", "", PCT)
inp("ie", "GAAP 利息費用（年；多為債務發行成本攤銷）", "US$M", None, "=-h_q326_intexp*4", None, "Derived", SRC["R26Q3"] + "；Q3 2026 3.545×4", "零息可轉債無票息", "", "0.0")
inp("tax_g", "GAAP 稅率（稅前利益為正時）", "%", 0.15, 0.20, 0.25, "Assumed", SRC["R26Q3"] + "；Q4 指引假設稅率約 20%（Interested-party）；美國與英國遞延所得稅資產仍有全額評價準備", "損失年度稅額取 tax_floor", "", PCT)
inp("tax_floor", "GAAP 所得稅下限（海外獲利地區稅）", "US$M", 10, 14, 20, "Derived", SRC["R26Q3"] + "；九個月 10.337；FY2025 9.561", "", "", "0.0")
inp("tax_ng", "非 GAAP 稅率", "%", 0.18, 0.20, 0.22, "Derived", SRC["R26Q3"] + "；九個月非 GAAP 稅額 87.575÷非 GAAP 稅前 433.067＝20.2%", "公司自訂 non-GAAP", INC_CO, PCT)
inp("tax_c0", "DCF 現金稅率 FY2027（NOPAT 用；正 EBIT 才課稅）", "%", 0.04, 0.08, 0.15, "Assumed", SRC["K25"] + "；美國聯邦 NOL 1,859.1、州 988.3、英國 269.8；九個月已付所得稅 6.563（10-Q）", "第 40 條：NOL 與評價準備使現金稅率低於模型稅率；FY2027 起線性升到 tax_T（FY2032）", "", PCT)
inp("tax_T", "DCF 現金稅率 FY2032 起（含延伸期）與終值（NOL 用盡後）", "%", 0.17, 0.21, 0.25, "Assumed", "美國聯邦法定稅率 21%", "", "", PCT)
inp("dep_pct", "折舊（不含無形資產攤銷）占營收", "%", 0.06, "=(h_ttm_da-h_ttm_amort)/h_ttm_rev", 0.10, "Derived", SRC["R26Q3"] + "；TTM 折舊攤銷減攤銷", "", "", PCT)
inp("cx_pct", "資本支出（不動產廠房設備＋資本化內部使用軟體）占營收", "%", 0.11, "=AVERAGE((h_cx_22+h_capsw_22)/h_rev_22,(h_cx_23+h_capsw_23)/h_rev_23,(h_cx_24+h_capsw_24)/h_rev_24,(h_cx_25+h_capsw_25)/h_rev_25)", 0.18, "Derived", SRC["R25Q4"] + "等；FY2022–FY2025 平均", "公司 FY2026 網路資本支出指引 14%–15%（Interested-party，只作參照）；2026-10 新簽運算與機房協議 461.1（3–10 年，未折現）支持高於近年水準的區間上緣", "", PCT)
inp("nwc_r", "營運資金淨流入 ÷ 營收增量（含遞延收入、遞延合約成本、租賃）", "比率", 0.05, "=h_nwc_25/(h_rev_25-h_rev_24)", 0.20, "Derived", "現金流量表逐項（OCF−淨損失−股票薪酬−折舊攤銷−其他非現金；Hist 頁）：FY2025 70.7÷498.3；FY2024 18.4÷372.9；9M 2026 99.5÷564.9", "第 23 條：遞延收入增加為流入；符號：正值＝流入", "", "0.00")
inp("sbc_nc", "現金流量表股票薪酬 ÷ 含雇主稅股票薪酬", "比率", 0.90, 0.92, 1.00, "Derived", SRC["R25Q4"] + "；FY2025 451.454÷489.938", "只用於公司口徑 FCF（營業現金流）推算，不進 DCF", "", "0.00")
inp("bb", "年度買回（占用現金，不計入 DCF）", "US$M", 0, 0, 500, "Assumed", SRC["Q26Q3"] + "；股東權益表無買回，未見買回授權", "基準 0", "", N0)
inp("dil", "年度淨發行（股票薪酬）占股數", "%", 0.010, 0.020, 0.030, "Derived", "流通股（Class A＋B）：2024-12-31 344.855→2025-12-31 351.887（+2.0%）→2026-09-30 358.240", "", "", PCT)
inp("cogs_sh", "營業成本占總成本（營業成本＋營業費用，含重組）", "比例", None, "=h_ttm_cogs/(h_ttm_cogs+h_ttm_opex)", None, "Derived", SRC["R26Q3"] + "；TTM", "只決定營業成本與營業費用的切分，不影響營業利益；毛利率下降（FY2024 77.3%→TTM 71.9%，免費轉付費流量成本、第三方技術服務、機房）反映在此比例的歷史值，不預測", "", "0.0000")

sec("F. 目標價規則與同業")
inp("w_dcf", "目標價中 DCF 的權重（其餘＝同業 P/S 的 Comparable）", "%", 0.3, 0.5, 0.7, "Assumed", "原則第 4 節（預設各半）", "", "", PCT)
inp("tp_wA", "情境權重 A", "%", None, 0.25, None, "Assumed", "原則第 8 節（25／50／25）", "", "", PCT)
inp("tp_wB", "情境權重 B", "%", None, 0.50, None, "Assumed", "同上", "", "", PCT)
inp("tp_wC", "情境權重 C", "%", None, 0.25, None, "Assumed", "同上", "", "", PCT)
_PSS = "共用庫 software_ai/data/relmult_hist/out/peer_ps_%s_cloudflare.json（%%s；市值÷最新 TTM 營收；" % PXD + PSJ["source"] + "）"
inp("ps_date", "同業 P/S 價格日（最近者）", "日期", None, D.strptime(max(PEER_DATE0.values()), "%Y-%m-%d"), None, "Verified", f"共用庫 peer_ps_{PXD}_cloudflare.json", "六家與 Zscaler 對照列的價格日皆為現價日（peer_ps.d/%s；價格取 data/px/closes_%s.csv；股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv）；逐家逾期天數見 Recon 第 4 節" % (PXD, PXD, PXD), "", "yyyy-mm-dd")
for k, tk, nm in PEERS:
    inp("ps_" + k, ("對照（不計入中位）：" if k == "zs" else "") + f"同業 P/S {nm}（{tk}）", "x", None, PSG["peers"][tk], None, "Verified", _PSS % tk, "股權口徑；價格日見 stale 欄：" + "、".join(x for x in PSG["stale"] if x.startswith(tk + "(")), "", "0.00")
inp("ps_net", f"Cloudflare 自身 P/S（{PXC['date']}）", "x", None, PSJ["companies"]["cloudflare"]["own_ps"], None, "Verified", _PSS % "NET", "市值÷TTM 營收；只作對照列，不進模型", "", "0.00")
inp("rel_adj", "相對倍數調整係數（本公司 ÷ 同業中位數的歷史相對倍數；套用於同業 P/S 主腿）", "x", "=rel_lo", "=rel_med", "=rel_hi", "Derived", "software_ai/data/tools/rel_target.py：共用歷史庫 NET 對六家同業重算（不含 Zscaler）；base_source：" + RELG["base_source"] + "；同業 " + "、".join(RELG["peers"]) + "；RelHist 頁逐點", "基準＝PS 與 PSG 兩讀數的幾何平均；PSG 的成長比兩邊都用目標日往前四季，本公司用核心營收（不含 CPU 運算合約，和同業法的營收同口徑）；低／高夾在自身近 20 季範圍；ps_only、psg_only 另列 Sens 案；列入承重輸入（第 18 條）", "", "0.00")
inp("cmp_sh", "同業法股數口徑（0＝目標時點基本流通股數；1＝評價日稀釋股數，前一版做法）", "0／1", None, 0, 1, "Derived", "software_ai/docs/plan/歷史相對倍數_PS與PSG.md 第 5 節第 1 條", "同業與歷史 P/S 的市值都是收盤 × 基本流通股數，所以同業法除以基本股數（FY2027 年底，已含每年淨發行）；DCF 與合約現值仍用稀釋股數", "", "0")

sec("G. 只作對照的公司指引、目標與共識（指引為 Interested-party；只有第四季指引中點進入第四季預測，其餘不進模型）")
for k, it, u, v, f, src in [
    ("g_rev_q4_lo", "FY2026 Q4 營收指引（低；2026-12-14 上調，原 845）", "US$M", 875.0, N0, "PD14"), ("g_rev_q4_hi", "FY2026 Q4 營收指引（高；原 846）", "US$M", 876.0, N0, "PD14"),
    ("g_ng_q4_lo", "FY2026 Q4 非 GAAP 營業利益指引（低；原 156）", "US$M", 186.0, N0, "PD14"), ("g_ng_q4_hi", "FY2026 Q4 非 GAAP 營業利益指引（高；原 157）", "US$M", 187.0, N0, "PD14"),
    ("g_eps_q4", "FY2026 Q4 非 GAAP EPS 指引（約 379 百萬股）", "US$", 0.49, N2, "PD14"),
    ("g_rev_lo", "FY2026 全年營收指引（低；2026-12-14 上調，原 2,963）", "US$M", 2993.0, N0, "PD14"), ("g_rev_hi", "FY2026 全年營收指引（高）", "US$M", 2994.0, N0, "PD14"),
    ("g_ng_lo", "FY2026 全年非 GAAP 營業利益指引（低）", "US$M", 492.0, N0, "PD14"), ("g_ng_hi", "FY2026 全年非 GAAP 營業利益指引（高）", "US$M", 493.0, N0, "PD14"),
    ("g_eps_lo", "FY2026 非 GAAP EPS 指引", "US$", 1.41, N2, "PD14"), ("g_eps_hi", "FY2026 非 GAAP EPS 指引（上緣；單點）", "US$", 1.41, N2, "PD14"),
    ("g_sh", "FY2026 非 GAAP 稀釋加權股數指引", "百萬股", 376.0, N0, "R26Q3"),
    ("g_cx_lo", "FY2026 網路資本支出指引（占營收，低）", "%", 0.14, PCT, "TR1Q"), ("g_cx_hi", "FY2026 網路資本支出指引（占營收，高）", "%", 0.15, PCT, "TR1Q")]:
    inp(k, it, u, None, v, None, "Interested-party", SRC[src] + "；Financial Outlook／電話會議", "只作對照，不進模型", INC_CO + "；只作對照，不進模型", f)
for k, it, u, v, f, src, hint in [
    ("g3_rev_fy_lo", "FY2026 全年營收指引（低；2026-11-05 Q3 財報）", "US$M", 2963.0, N0, "R26Q3", "舊指引"), ("g3_rev_fy_hi", "FY2026 全年營收指引（高；Q3 財報）", "US$M", 2964.0, N0, "R26Q3", ""),
    ("g1_rev_fy_lo", "FY2026 全年營收指引（低；2026-05-07 Q1 財報）", "US$M", 2805.0, N0, "TR1Q", "舊指引"), ("g1_rev_fy_hi", "FY2026 全年營收指引（高；Q1 財報）", "US$M", 2813.0, N0, "TR1Q", ""),
    ("g2_rev_fy_lo", "FY2026 全年營收指引（低；2026-08-06 Q2 財報）", "US$M", 2864.0, N0, "R26Q2", "舊指引"), ("g2_rev_fy_hi", "FY2026 全年營收指引（高；Q2 財報）", "US$M", 2870.0, N0, "R26Q2", ""),
    ("g2_rev_q3_lo", "FY2026 Q3 營收指引（低；Q2 財報）", "US$M", 736.0, N0, "R26Q2", "舊指引"), ("g2_rev_q3_hi", "FY2026 Q3 營收指引（高；Q2 財報）", "US$M", 737.0, N0, "R26Q2", ""),
    ("g1_rev_q2_lo", "FY2026 Q2 營收指引（低；Q1 財報）", "US$M", 664.0, N0, "TR1Q", "舊指引"), ("g1_rev_q2_hi", "FY2026 Q2 營收指引（高；Q1 財報）", "US$M", 665.0, N0, "TR1Q", ""),
    ("g0_rev_fy_lo", "FY2026 全年營收指引（低；2026-02-10 Q4 財報）", "US$M", 2785.0, N0, "R25Q4", "舊指引"), ("g0_rev_fy_hi", "FY2026 全年營收指引（高；Q4 財報）", "US$M", 2795.0, N0, "R25Q4", "")]:
    inp(k, it, u, None, v, None, "Interested-party", SRC[src] + "；Financial Outlook", "舊指引，只作新舊並列與季實績對照，不進模型", INC_CO + "；只作對照，不進模型", f)
inp("t_rev28", "管理層目標：2028 年底前年化營收 5,000", "US$M", None, 5000.0, None, "Interested-party", SRC["ID26"] + "；投影片 180（版面混亂，配對為推定）", "年化營收（非全年營收）；只作對照，不進模型", INC_CO + "；只作對照，不進模型", N0)
inp("t_om", "管理層長期模型：營業利益率 30%", "%", None, 0.30, None, "Interested-party", SRC["ID26"] + "；投影片 186（口徑未標，推定 non-GAAP）", "只作對照，不進模型", INC_CO + "；只作對照，不進模型", PCT)
inp("t_fcf", "管理層長期模型：自由現金流率 30%–35%（取低端）", "%", None, 0.30, None, "Interested-party", SRC["ID26"] + "；投影片 186", "只作對照，不進模型", INC_CO + "；只作對照，不進模型", PCT)
inp("cons_rev27", "共識 FY2027 營收（30 家，2026-11-09，財報後）", "US$M", None, 3890.0, None, "Interested-party", SRC["SWS"], "財報前為 3,700；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", N0)
inp("cons_eps27", "共識 FY2027 EPS（口徑未標，數值接近 GAAP；30 家）", "US$", None, 0.014, None, "Interested-party", SRC["SWS"], "財報前 0.064；Simply Wall St 轉載，非 GAAP／GAAP 口徑未明；只作對照，不進模型", INC_SELL + "；只作對照，不進模型", "0.000")
inp("cons_tp", "賣方共識目標價（30 家平均 341，2026-11-09）", "US$", 165, 341, 430, "Interested-party", SRC["SWS"] + "；對照 " + SRC["FC"] + "（34 家平均 343.42，中位 370，2026-10-22）", "共識目標價的最低、最高只作對照；個別券商財報後調高目標價（如 Citi 318）見研究包", INC_SELL + "；只作對照，不進模型", N2)

sec("H. CPU 運算基礎設施合約（2026-12-10 簽約；單一 AI 公司客戶）")
inp("cc_on", "合約計入模型（1＝計入；0＝不計）", "0/1", 0, 1, None, "Verified", SRC["K8D"] + "；Item 1.01", "79 億美元是 CPU 運算合約的總付款；新聞稿的「逾 86 億」另加逾 7.5 億的雲端服務承諾。後者七年平均每年約 1.1 億，前期較低，視為已含在核心成長內，不另加（避免重複）；若它是額外的，屬上檔，幅度小於核心成長高案", "", "0")
inp("cc_tot", "合約總付款（各批自驗收起 84 個月）", "US$M", 6300, 7900, None, "Interested-party", SRC["K8D"] + "；「aggregate payments … approximately $7.9 billion」", "低＝少收 20%（延遲折扣、可用率扣款、部分終止；Assumed），資本支出不變", INC_CO, N0)
inp("cc_r27", "合約營收 FY2027（下半年開始認列）", "US$M", 125, 250, None, "Interested-party", SRC["PD14"] + "；簡報：2026 年與 2027 上半年為 0、2027 下半年 250", "第二季末交付約 45%，年底全部到位；低＝晚一季", INC_CO, N0)
inp("cc_ry", "合約營收 FY2028–FY2033（每年）", "US$M", None, "=1125*cc_tot/7900", None, "Interested-party", SRC["PD14"] + "；全年運轉率 1,125", "FY2034 為剩餘金額", INC_CO, N0)
inp("cc_m", "合約營業利益率（扣折舊與機房成本後）", "%", 0.44, 0.55, 0.65, "Assumed", "低：公司 2025 年單位經濟利潤率 44%，公司只說合約對它有增益；該指標與營業利益率口徑不同，這裡只當保守下限（" + SRC["PD14"] + "）；高：" + SRC["BN14"] + "：毛利率約 66%（七年折舊）、增量費用 1%", "公司沒有揭露合約利潤率；基準取兩者中間。折舊改五年時券商估毛利率 54%", INC_CO, PCT)
inp("cc_cx", "合約增量資本支出合計", "US$M", None, 2300, 2650, "Interested-party", SRC["K8D"] + "；約一半在 2026 年第四季、約 40% 在 2027 上半年、其餘在第三季", "高＝超支 15%（Assumed）；折舊七年，與合約營收同比例攤", INC_CO, N0)
inp("cc_ps", "合約營收套用同業 P/S 的比例（0＝用現值計價；1＝與核心營收同倍數）", "比例", None, 0.0, 1.0, "Assumed", "無直接證據", "合約有期限、單一客戶、每 1 元年營收要先投 2 元設備，不適用本模型給核心營收的高倍數 P/S（同業中位 × 相對倍數，現值見 Val 頁），所以同業法只加合約現值；高案是市場可能的作法", "", "0.0")

# ====================================================================== 歷史資料（Verified 取自財報；單位 US$M）
S3 = "R25Q4（FY2024–25）；R23Q4（FY2022–23）；R21Q4（FY2021）"
def _s(k): return {"R25Q4": SRC["R25Q4"], "R23Q4": SRC["R23Q4"], "R21Q4": SRC["R21Q4"]}.get(k, SRC.get(k, k))
ASRC = "Cloudflare 年度新聞稿：FY2025 " + SRC["R25Q4"] + "；FY2022–23 " + SRC["R23Q4"] + "；FY2021 " + SRC["R21Q4"]
HIST = [  # (鍵, 項目, 單位, {年: 值}, 標記, 來源, 誘因)
 ("rev", "合併營收", "US$M", {2021: 656.426, 2022: 975.241, 2023: 1296.745, 2024: 1669.626, 2025: 2167.937}, "Verified", ASRC, ""),
 ("cogs", "營業成本", "US$M", {2021: 147.134, 2022: 232.610, 2023: 307.005, 2024: 378.702, 2025: 552.525}, "Verified", ASRC, ""),
 ("sm", "銷售與行銷費用", "US$M", {2021: 328.065, 2022: 465.762, 2023: 599.117, 2024: 745.791, 2025: 920.817}, "Verified", ASRC, ""),
 ("rd", "研發費用", "US$M", {2021: 189.408, 2022: 298.303, 2023: 358.143, 2024: 421.374, 2025: 512.489}, "Verified", ASRC, ""),
 ("ga", "一般與行政費用", "US$M", {2021: 119.503, 2022: 179.769, 2023: 217.965, 2024: 278.520, 2025: 389.311}, "Verified", ASRC, ""),
 ("ebit", "GAAP 營業損益", "US$M", {2021: -127.684, 2022: -201.203, 2023: -185.485, 2024: -154.761, 2025: -207.205}, "Verified", ASRC, ""),
 ("intinc", "利息收入", "US$M", {2021: 1.970, 2022: 14.877, 2023: 68.167, 2024: 87.426, 2025: 131.219}, "Verified", ASRC, ""),
 ("intexp", "利息費用（負值）", "US$M", {2021: -49.234, 2022: -4.984, 2023: -5.872, 2024: -5.196, 2025: -8.766}, "Verified", ASRC, ""),
 ("oth", "其他損益（含債務清償損失）", "US$M", {2021: "=-72.234-0.794", 2022: 0.577, 2023: "=-50.300-4.372", 2024: 1.660, 2025: -7.954}, "Verified", ASRC, "FY2021、FY2023 為兩項相加（債務清償損失與其他）"),
 ("pti", "稅前損益", "US$M", {2021: -247.976, 2022: -190.733, 2023: -177.862, 2024: -70.871, 2025: -92.706}, "Verified", ASRC, ""),
 ("tax", "所得稅費用", "US$M", {2021: 12.333, 2022: 2.648, 2023: 6.087, 2024: 7.929, 2025: 9.561}, "Verified", ASRC, ""),
 ("ni", "GAAP 淨損", "US$M", {2021: -260.309, 2022: -193.381, 2023: -183.949, 2024: -78.800, 2025: -102.267}, "Verified", ASRC, ""),
 ("eps", "GAAP 每股盈餘（基本＝稀釋）", "US$", {2021: -0.83, 2022: -0.59, 2023: -0.55, 2024: -0.23, 2025: -0.29}, "Verified", ASRC, ""),
 ("shb", "基本加權股數", "百萬股", {2021: 312.321, 2022: 326.332, 2023: 333.656, 2024: 341.411, 2025: 348.421}, "Verified", ASRC, ""),
 ("ngebit", "Non-GAAP 營業利益", "US$M", {2021: -7.024, 2022: 35.679, 2023: 122.017, 2024: 230.111, 2025: 303.851}, "Interested-party", ASRC, INC_CO),
 ("sbc", "股票薪酬（含雇主稅；調節項）", "US$M", {2021: 117.334, 2022: 217.766, 2023: 287.500, 2024: 356.423, 2025: 489.938}, "Interested-party", ASRC, INC_CO),
 ("amort", "收購無形資產攤銷（調節項）", "US$M", {2021: 2.946, 2022: 15.169, 2023: 20.002, 2024: 12.747, 2025: 14.998}, "Interested-party", ASRC, INC_CO),
 ("ngni", "Non-GAAP 淨利", "US$M", {2022: 44.438, 2023: 169.674, 2024: 269.013, 2025: 342.882}, "Interested-party", ASRC, INC_CO),
 ("ngeps", "Non-GAAP 稀釋 EPS", "US$", {2022: 0.13, 2023: 0.49, 2024: 0.75, 2025: 0.93}, "Interested-party", ASRC, INC_CO),
 ("ngsh", "Non-GAAP 稀釋加權股數", "百萬股", {2024: 357.686, 2025: 370.274}, "Interested-party", ASRC, INC_CO),
 ("ocf", "營業活動現金流", "US$M", {2021: 64.648, 2022: 123.595, 2023: 254.406, 2024: 380.429, 2025: 603.114}, "Verified", ASRC, ""),
 ("cx", "不動產廠房設備購置", "US$M", {2021: 92.986, 2022: 143.606, 2023: 114.396, 2024: 185.037, 2025: 315.617}, "Verified", ASRC, ""),
 ("capsw", "資本化內部使用軟體", "US$M", {2021: 14.752, 2022: 19.758, 2023: 20.546, 2024: 28.477, 2025: 26.935}, "Verified", ASRC, ""),
 ("fcf", "自由現金流（OCF − 購置 − 資本化軟體）", "US$M", {2021: -43.090, 2022: -39.769, 2023: 119.464, 2024: 166.915, 2025: 260.562}, "Verified", ASRC, "公司定義"),
 ("da", "折舊與攤銷（現金流量表）", "US$M", {2021: 66.607, 2022: 102.335, 2023: 135.820, 2024: 127.722, 2025: 189.742}, "Verified", ASRC, ""),
 ("sbcc", "股票薪酬（現金流量表）", "US$M", {2021: 90.136, 2022: 202.777, 2023: 273.989, 2024: 338.461, 2025: 451.454}, "Verified", ASRC, ""),
 ("onc", "其他非現金項目（淨額，現金流量表）", "US$M", {2024: -25.330, 2025: -6.543}, "Verified", "R25Q4 現金流量表（逐項彙總）", ""),
 ("cashinv", "現金與可供出售證券（年底）", "US$M", {2021: 1821.8, 2022: 1649.937, 2023: 1673.744, 2024: 1855.919, 2025: 4101.251}, "Verified", ASRC, ""),
 ("gp_ng", "Non-GAAP 毛利", "US$M", {2024: 1313.605, 2025: 1643.189}, "Interested-party", SRC["R25Q4"], INC_CO),
 ("emp", "員工數（年底）", "人", {2023: 3682, 2024: 4263, 2025: 5156}, "Verified", SRC["K25"] + "；Item 1", ""),
 ("lc", "大客戶數（年化營收 100 千美元以上）", "個", {2024: 3497, 2025: 4298}, "Interested-party", SRC["R25Q4"], "公司自訂指標，口徑為年化營收"),
 ("geo_us", "營收：美國（FY2025）", "US$M", {2025: 1073.0}, "Verified", SRC["K25"] + "；地區別營收", ""),
 ("geo_emea", "營收：EMEA（FY2025）", "US$M", {2025: 598.6}, "Verified", SRC["K25"] + "；地區別營收", ""),
 ("geo_apac", "營收：APAC（FY2025）", "US$M", {2025: 329.8}, "Verified", SRC["K25"] + "；地區別營收", ""),
 ("geo_oth", "營收：其他（FY2025）", "US$M", {2025: 166.6}, "Verified", SRC["K25"] + "；地區別營收", ""),
]
# 衍生列（公式；以年度欄名稱組字）
def _yy(y): return str(y)[2:]
HIST_F = [
 ("opex", "營業費用（銷售＋研發＋一般行政；2025 年起無重組）", "US$M", {y: f"=h_sm_{_yy(y)}+h_rd_{_yy(y)}+h_ga_{_yy(y)}" for y in range(2021, 2026)}, "Derived", "上列相加", ""),
 ("othadj", "其他非 GAAP 調節項（併購、法律、租賃減損；調節表倒推）", "US$M", {y: f"=h_ngebit_{_yy(y)}-h_sbc_{_yy(y)}-h_amort_{_yy(y)}-h_ebit_{_yy(y)}" for y in range(2021, 2026)}, "Derived", "非 GAAP 營業利益 − 股票薪酬 − 攤銷 − GAAP 營業損益", ""),
 ("nwc", "營運資金淨流入（現金流量表倒推）", "US$M", {y: f"=h_ocf_{_yy(y)}-h_ni_{_yy(y)}-h_sbcc_{_yy(y)}-h_da_{_yy(y)}-h_onc_{_yy(y)}" for y in (2024, 2025)}, "Derived", "OCF − 淨損 − 股票薪酬 − 折舊攤銷 − 其他非現金；正值＝流入", ""),
 ("ptx", "雇主薪資稅（調節項股票薪酬〔含雇主稅〕− 現金流量表股票薪酬；G14 量測）", "US$M", {y: f"=h_sbc_{_yy(y)}-h_sbcc_{_yy(y)}" for y in range(2021, 2026)}, "Derived", "上列相減", ""),
 ("ptxr", "雇主薪資稅占營收", "%", {y: f"=h_ptx_{_yy(y)}/h_rev_{_yy(y)}" for y in range(2021, 2026)}, "Derived", "上列相除", ""),
 ("sbcr_cf", "股票薪酬占營收（現金流量表口徑，不含雇主稅；G14 統一口徑）", "%", {y: f"=h_sbcc_{_yy(y)}/h_rev_{_yy(y)}" for y in range(2021, 2026)}, "Derived", "現金流量表股票薪酬÷營收", ""),
 ("sbcr_tot", "股票薪酬占營收（調節項，含雇主稅；前一版口徑，只作對照）", "%", {y: f"=h_sbc_{_yy(y)}/h_rev_{_yy(y)}" for y in range(2021, 2026)}, "Derived", "調節項股票薪酬÷營收", ""),
 ("chk_pl", "檢查：營收 − 營業成本 − 營業費用 − GAAP 營業損益", "US$M", {y: f"=h_rev_{_yy(y)}-h_cogs_{_yy(y)}-h_opex_{_yy(y)}-h_ebit_{_yy(y)}" for y in range(2021, 2026)}, "Derived", "應為 0", ""),
 ("chk_pt", "檢查：GAAP 營業損益＋利息收入＋利息費用＋其他 − 稅前損益", "US$M", {y: f"=h_ebit_{_yy(y)}+h_intinc_{_yy(y)}+h_intexp_{_yy(y)}+h_oth_{_yy(y)}-h_pti_{_yy(y)}" for y in range(2021, 2026)}, "Derived", "應為 0", ""),
 ("chk_geo", "檢查：地區別營收合計 − 合併營收（FY2025）", "US$M", {2025: "=h_geo_us_25+h_geo_emea_25+h_geo_apac_25+h_geo_oth_25-h_rev_25"}, "Derived", "四捨五入至 0.1，差 0.1", ""),
]
# 九個月（2025、2026）與 Q3 2026 單季：(鍵, 項目, 單位, 9M25, 9M26, Q3'26, 是否流量, 標記, 誘因)
Q9 = [
 ("rev", "合併營收", "US$M", 1553.430, 2118.329, 782.513, True, "Verified", ""),
 ("cogs", "營業成本", "US$M", 390.569, 605.981, None, True, "Verified", ""),
 ("sm", "銷售與行銷費用", "US$M", 669.679, 885.709, None, True, "Verified", ""),
 ("rd", "研發費用", "US$M", 370.602, 478.662, None, True, "Verified", ""),
 ("ga", "一般與行政費用", "US$M", 280.551, 321.882, None, True, "Verified", ""),
 ("restr", "重組費用（2026-05 計畫，約 20% 人力）", "US$M", 0.0, 161.711, None, True, "Verified", ""),
 ("ebit", "GAAP 營業損益", "US$M", -157.971, -335.616, -67.926, True, "Verified", ""),
 ("intinc", "利息收入", "US$M", 89.334, 125.461, 45.363, True, "Verified", ""),
 ("intexp", "利息費用（負值）", "US$M", -5.879, -9.197, -3.545, True, "Verified", ""),
 ("oth", "其他損益", "US$M", -7.682, 2.716, None, True, "Verified", ""),
 ("pti", "稅前損益", "US$M", -82.198, -216.636, None, True, "Verified", ""),
 ("tax", "所得稅費用", "US$M", 7.992, 10.337, None, True, "Verified", ""),
 ("ni", "GAAP 淨損", "US$M", -90.190, -226.973, -34.065, True, "Verified", ""),
 ("ngebit", "Non-GAAP 營業利益", "US$M", 214.254, 306.292, 137.084, True, "Interested-party", INC_CO),
 ("ngni", "Non-GAAP 淨利", "US$M", 236.099, 345.492, 143.696, True, "Interested-party", INC_CO),
 ("sbc", "股票薪酬（含雇主稅；調節項）", "US$M", 357.587, 442.153, 174.103, True, "Interested-party", INC_CO),
 ("amort", "收購無形資產攤銷（調節項）", "US$M", 10.686, 23.868, 9.216, True, "Interested-party", INC_CO),
 ("acq", "併購相關費用（調節項）", "US$M", 0.112, 2.503, None, True, "Interested-party", INC_CO),
 ("lease", "租賃減損（調節項）", "US$M", 3.840, 0.006, None, True, "Interested-party", INC_CO),
 ("legal", "法律準備（調節項）", "US$M", 0.0, 11.667, None, True, "Interested-party", INC_CO),
 ("da", "折舊與攤銷（現金流量表）", "US$M", 137.156, 190.545, None, True, "Verified", ""),
 ("sbcc", "股票薪酬（現金流量表）", "US$M", 327.829, 441.742, None, True, "Verified", ""),
 ("onc", "其他非現金項目（淨額）", "US$M", -1.542, -13.532, None, True, "Verified", ""),
 ("ocf", "營業活動現金流", "US$M", 412.703, 491.259, 215.365, True, "Verified", ""),
 ("cx", "不動產廠房設備購置", "US$M", 230.427, 237.001, None, True, "Verified", ""),
 ("capsw", "資本化內部使用軟體", "US$M", 21.158, 31.720, None, True, "Verified", ""),
 ("fcf", "自由現金流（公司定義）", "US$M", 161.118, 222.538, 82.080, True, "Verified", ""),
 ("gp_ng", "Non-GAAP 毛利", "US$M", 1183.010, 1541.164, None, True, "Interested-party", INC_CO),
 ("ngsh", "Non-GAAP 稀釋加權股數", "百萬股", 368.126, 374.584, 376.461, False, "Interested-party", INC_CO),
 ("shb", "基本加權股數", "百萬股", 347.519, 354.588, 357.126, False, "Verified", ""),
 ("ngeps", "Non-GAAP 稀釋 EPS", "US$", 0.64, 0.92, 0.38, False, "Interested-party", INC_CO),
 ("eps", "GAAP 每股盈餘", "US$", -0.26, -0.64, None, False, "Verified", ""),
]
Q9_BAL = [  # (鍵, 項目, 值, 日期)
 ("cash", "現金及約當現金（2026-09-30）", 1969.500), ("afs", "可供出售證券（2026-09-30）", 3159.193), ("cashq2", "現金與可供出售證券（2026-06-30）", 4162.8),
 ("cv30", "2030 年可轉換票據本金（零息）", 2000.0), ("cv31", "2031 年可轉換票據本金（零息）", 2500.0), ("intang", "收購無形資產淨額（2026-09-30）", 48.153)]
TKT = ["Luna", "Terra", "Sol"]
def tkv(name): return TK["items"][name]["values"]

# ====================================================================== 寫入輔助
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
    ws["A2"] = "研究包：software_ai/cloudflare/data/（research_cloudflare.md、facts_cloudflare.csv）；每列單一主要標記（Verified／Interested-party／Analogy／Assumed／Derived）；本版未做先驗。"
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
    r += 1; ws.cell(r, 1, "J. 情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    for j, h in enumerate(["鍵", "項目", "單位", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）"]): ws.cell(r, j + 1, h).font = BOLD
    ws.cell(r, 8, "說明").font = BOLD
    global SCN_HDR; SCN_HDR = r
    r += 1
    for k, item, unit, trip, why in [
        ("n32", "受保護代理身分數 FY2032", "個", ("n32_A", "n32_B", "n32_C"), "引用 In 頁 n32_A／n32_B／n32_C；分化依據：代理身分是否被另行計價（unit_economics P_n32 區間 0.20–3.00），無直接量測，Assumed"),
        ("m32", "模組加購 FY2032", "%", ("m32_A", "m32_B", "m32_C"), "引用 In 頁 m32_A／m32_B／m32_C；分化依據：攻擊面擴大是否帶動平台化加購（P_m32 區間 3–25%）"),
        ("e32", "AI 原生競爭價格侵蝕 FY2032", "%", ("e32_A", "e32_B", "e32_C"), "引用 In 頁 e32_A／e32_B／e32_C；分化依據：基礎安全功能是否被模型商與雲端大廠內建（P_e32 區間 0–15%）"),
        ("k32", "AI 資安分析次數 FY2032", "次/年", ("k32_A", "k32_B", "k32_C"), "引用 In 頁 k32_A／k32_B／k32_C；分化依據：代理活動量（影響推論成本，方向與營收增量同向）"),
        ("w32", "代理工作負載乘數 FY2032（用量型）", "比例", ("w32_A", "w32_B", "w32_C"), "引用 In 頁 w32_A／w32_B／w32_C；分化依據：非人類流量是否轉為付費用量（U_w32 區間 25%–100%）"),
        ("ue32", "工作負載被替代 FY2032（用量型）", "比例", ("ue32_A", "ue32_B", "ue32_C"), "引用 In 頁 ue32_A／ue32_B／ue32_C；分化依據：超大規模雲端對 GPU 利用率與價格戰（U_e32 區間 0–20%）"),
        ("mk", "AI 推論轉售加成 FY2032（用量型）", "比例", ("mk_A", "mk_B", "mk_C"), "引用 In 頁 mk_A／mk_B／mk_C；分化依據：轉售定價能力（U_mk 區間 0–100%）；FY2026 取基準 mk_B"),
        ("scn_w", "情境權重", "%", ("tp_wA", "tp_wB", "tp_wC"), "引用 In 頁 tp_wA／tp_wB／tp_wC；情境名稱依 AI 對單位經濟的方向，不暗示機率；受保護單位數成長（gu_27、gu_32）與核心用量基礎成長（gb_27、gb_32）三情境相同：無機制與證據支持分化，寫明不分化")]:
        ws.cell(r, 1, k); ws.cell(r, 2, item); ws.cell(r, 3, unit)
        for j, kk in enumerate(trip): ws.cell(r, 4 + j, f"=E{INROW[kk]}")
        ws.cell(r, 8, why); r += 1
    for col, w in zip("ABCDEFGHIJ", (14, 52, 10, 11, 12, 11, 16, 60, 70, 40)): ws.column_dimensions[col].width = w
    global INLAST, INROWS
    INLAST = r; INROWS = INROW
    # ---------------- Hist
    wh = S["Hist"]
    wh["A1"] = "Hist — 歷史財務（US$M，會計年度＝曆年）；公式只引用本頁儲存格（定義名稱 h_<鍵>_<年>、h_9m25_<鍵>、h_9m26_<鍵>、h_q326_<鍵>、h_ttm_<鍵>）"
    for j, h in enumerate(["鍵", "項目", "單位", "FY2021", "FY2022", "FY2023", "FY2024", "FY2025", "標記", "來源", "來源誘因"]): wh.cell(3, j + 1, h).font = BOLD
    r = 4
    for k, item, unit, vals, tag, src, inc in HIST + HIST_F:
        wh.cell(r, 1, k); wh.cell(r, 2, item); wh.cell(r, 3, unit)
        for y, v in vals.items():
            c = wh[f"{HC[y]}{r}"]; c.value = v; c.font = BLUE if not (isinstance(v, str) and v.startswith("=h_")) else Font(color="000000")
            c.number_format = "0.0%" if unit == "%" else "#,##0.0##"
            bname(wb, f"h_{k}_{_yy(y)}", f"Hist!${HC[y]}${r}")
        wh.cell(r, 9, tag); wh.cell(r, 10, _s(src)); wh.cell(r, 11, inc); r += 1
    rr = r + 1
    wh.cell(rr, 1, "九個月（2025、2026）與 Q3 2026 單季，以及 TTM（至 2026-09-30）：TTM＝FY2025 − 9M 2025 ＋ 9M 2026（Derived）；實績來自 8-K 附件 99.1（2026-11-05）與 10-Q").font = BOLD; rr += 1
    for j, h in enumerate(["鍵", "項目", "單位", "9M 2025", "9M 2026", "Q3 2026", "FY2025", "TTM", "標記", "來源", "來源誘因"]): wh.cell(rr, j + 1, h).font = BOLD
    rr += 1
    SQ = SRC["R26Q3"] + "；同表見 " + SRC["Q26Q3"] + "（九個月與上年同期欄）"
    for k, item, unit, a, b, q, flow, tag, inc in Q9:
        wh.cell(rr, 1, k); wh.cell(rr, 2, item); wh.cell(rr, 3, unit)
        for col, v, nm in ((4, a, f"h_9m25_{k}"), (5, b, f"h_9m26_{k}"), (6, q, f"h_q326_{k}")):
            if v is None: continue
            c = wh.cell(rr, col, v); c.font = BLUE; c.number_format = "#,##0.0##"; bname(wb, nm, f"Hist!${CL(col)}${rr}")
        if flow and k in {h[0] for h in HIST}:
            wh.cell(rr, 7, f"=h_{k}_25").number_format = "#,##0.0##"
            wh.cell(rr, 8, f"=G{rr}-D{rr}+E{rr}").number_format = "#,##0.0##"; bname(wb, f"h_ttm_{k}", f"Hist!$H${rr}")
        wh.cell(rr, 9, tag); wh.cell(rr, 10, SQ); wh.cell(rr, 11, inc); rr += 1
    # 9M 衍生列
    DER9 = [
     ("opex", "營業費用（銷售＋研發＋一般行政＋重組）", "US$M", "={n}_sm+{n}_rd+{n}_ga+{n}_restr", True),
     ("othadj", "其他非 GAAP 調節項（併購＋租賃減損＋法律準備）", "US$M", "={n}_acq+{n}_lease+{n}_legal", True),
     ("nwc", "營運資金淨流入（現金流量表倒推）", "US$M", "={n}_ocf-{n}_ni-{n}_sbcc-{n}_da-{n}_onc", True),
     ("chk_pl", "檢查：營收 − 營業成本 − 營業費用 − GAAP 營業損益", "US$M", "={n}_rev-{n}_cogs-{n}_opex-{n}_ebit", False),
     ("chk_br", "檢查：非 GAAP 營業利益 − 股票薪酬 − 攤銷 − 其他調節 − 重組 − GAAP 營業損益", "US$M", "={n}_ngebit-{n}_sbc-{n}_amort-{n}_othadj-{n}_restr-{n}_ebit", False),
     ("chk_pt", "檢查：GAAP 營業損益＋利息收入＋利息費用＋其他 − 稅前損益", "US$M", "={n}_ebit+{n}_intinc+{n}_intexp+{n}_oth-{n}_pti", False)]
    for k, item, unit, tpl, ttm in DER9:
        wh.cell(rr, 1, k); wh.cell(rr, 2, item); wh.cell(rr, 3, unit)
        for col, n in ((4, "h_9m25"), (5, "h_9m26")):
            c = wh.cell(rr, col, tpl.format(n=n)); c.number_format = "#,##0.0##"; bname(wb, f"{n}_{k}", f"Hist!${CL(col)}${rr}")
        if ttm:
            if k == "othadj" or k == "opex" or k == "nwc":
                wh.cell(rr, 7, f"=h_{k}_25").number_format = "#,##0.0##"
                wh.cell(rr, 8, f"=G{rr}-D{rr}+E{rr}").number_format = "#,##0.0##"; bname(wb, f"h_ttm_{k}", f"Hist!$H${rr}")
        wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相加減（檢查列應為 0）"); rr += 1
    # TTM 衍生
    wh.cell(rr, 1, "ttm_ngm"); wh.cell(rr, 2, "TTM Non-GAAP 營業利益率"); wh.cell(rr, 3, "%"); wh.cell(rr, 8, "=h_ttm_ngebit/h_ttm_rev").number_format = "0.0%"; wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相除"); rr += 1
    wh.cell(rr, 1, "ttm_sbc_cf"); wh.cell(rr, 2, "TTM 股票薪酬（現金流量表口徑，G14 口徑；含 2026-05 重組列的股票薪酬約 35，故偏高）÷ 營收"); wh.cell(rr, 3, "%"); wh.cell(rr, 8, "=h_ttm_sbcc/h_ttm_rev").number_format = "0.0%"; wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相除"); rr += 1
    wh.cell(rr, 1, "ttm_sbc"); wh.cell(rr, 2, "TTM 股票薪酬（調節項，含雇主稅；前一版口徑）÷ 營收"); wh.cell(rr, 3, "%"); wh.cell(rr, 8, "=h_ttm_sbc/h_ttm_rev").number_format = "0.0%"; wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相除"); rr += 1
    wh.cell(rr, 1, "ttm_fcfm"); wh.cell(rr, 2, "TTM 自由現金流率（公司定義）"); wh.cell(rr, 3, "%"); wh.cell(rr, 8, "=h_ttm_fcf/h_ttm_rev").number_format = "0.0%"; wh.cell(rr, 9, "Derived"); wh.cell(rr, 10, "上列相除"); rr += 2
    wh.cell(rr, 1, "資產負債表與債務（2026-09-30；Q3 2026 10-Q）").font = BOLD; rr += 1
    for k, item, v in Q9_BAL:
        wh.cell(rr, 1, k); wh.cell(rr, 2, item); wh.cell(rr, 3, "US$M")
        c = wh.cell(rr, 6, v); c.font = BLUE; c.number_format = "#,##0.0##"; bname(wb, f"h_q326_{k}" if k != "cashq2" else "h_cashq2_26", f"Hist!$F${rr}")
        wh.cell(rr, 9, "Verified"); wh.cell(rr, 10, SQ); rr += 1
    for col, w in zip("ABCDEFGHIJK", (10, 52, 8, 11, 11, 11, 11, 11, 16, 90, 40)): wh.column_dimensions[col].width = w
    # ---------------- Q（季度）
    wq = S["Q"]
    wq["A1"] = "Q — 2026 年各季營收與對指引的實績（Q1＝九個月 − 上半年，Derived）"
    for j, h in enumerate(["項目", "單位", "Q1 2026", "Q2 2026", "Q3 2026", "九個月合計", "九個月實績", "合計−實績", "標記", "來源", "來源誘因"]): wq.cell(3, j + 1, h).font = BOLD
    wq.cell(4, 1, "合併營收"); wq.cell(4, 2, "US$M")
    wq["C4"] = "=1335.816-696.061"; wq["D4"] = 696.061; wq["E4"] = "=h_q326_rev"
    for c in "CD": wq[f"{c}4"].font = BLUE
    wq["F4"] = "=SUM(C4:E4)"; wq["G4"] = "=h_9m26_rev"; wq["H4"] = "=F4-G4"
    wq.cell(4, 9, "Verified"); wq.cell(4, 10, SRC["R26Q2"] + "（Q2 696.061；上半年 1,335.816）；Q1＝上半年減 Q2（Derived）；Q3 " + SRC["R26Q3"])
    wq.cell(5, 1, "營收年增（公司新聞稿；Q1 與 Q3 為四捨五入）"); wq.cell(5, 2, "%")
    for col, v in zip("CDE", (0.335, 0.359, 0.392)): c = wq[f"{col}5"]; c.value = v; c.font = BLUE; c.number_format = "0.0%"
    wq.cell(5, 9, "Derived"); wq.cell(5, 10, "營收與上年同期相除（Q2 2025 512.316）；Q1、Q3 上年同期值未逐項取得，年增取自各季新聞稿標題數字與逐字稿")
    wq.cell(6, 1, "該季指引上緣（上一季財報時給出；Interested-party）"); wq.cell(6, 2, "US$M")
    wq["C6"] = "=g1_rev_q2_hi*0+NA()"; wq["C6"] = None
    wq["D6"] = "=g1_rev_q2_hi"; wq["E6"] = "=g2_rev_q3_hi"
    wq.cell(6, 9, "Interested-party"); wq.cell(6, 10, SRC["TR1Q"] + "；" + SRC["R26Q2"]); wq.cell(6, 11, INC_CO)
    wq.cell(7, 1, "實績 ÷ 指引上緣 − 1"); wq.cell(7, 2, "%")
    wq["D7"] = "=D4/D6-1"; wq["E7"] = "=E4/E6-1"
    for c in "DE": wq[f"{c}7"].number_format = "0.0%"
    wq.cell(7, 9, "Derived"); wq.cell(7, 10, "上列相除")
    wq.cell(8, 1, "Q1 2026 指引未取得（未找到）；公司對 2026 年每季都超越指引上緣，是參照，不進模型")
    wq.column_dimensions["A"].width = 60
    # ---------------- TK（Tokenomics 快照）
    wt = S["TK"]
    src = TK["source"]
    wt["A1"] = f"TK — Tokenomics 快照 {src['version']}（commit {src['commit'][:10]}；擷取 {src['extractedAt']}；檔案 {src['file']}；讀自 software_ai/cloudflare/data/tokenomics_snapshot_v22.6.json，不自行估 token 價格）"
    wt["A2"] = "推論成本只讀契約名稱 IF_PriceFresh／Cached／Out_<層級>、IF_TaskTok*、IF_TaskSucc_Terra（成功率只有 Terra，套到所有層級＝Analogy）；（注意：共用取數程式讀 Tokenomics 活頁簿 v22.6，文字資料庫現行值較高，Luna 0.051、Terra 0.268、Sol 0.210；此列只作對照，不進估值）；全成本 IF_FullCostDefault_<層級>（GB300 基準）只作「模型商自做的成本下限」對照。快照無 Astra 層級。"
    for j, h in enumerate(["項目", "契約名稱", "Luna（1）", "Terra（2）", "Sol（3）", "單位"]): wt.cell(3, j + 1, h).font = BOLD
    wt.cell(4, 1, "新鮮輸入價"); wt.cell(4, 2, "IF_PriceFresh_<層級>"); wt.cell(4, 6, "US$/百萬 token")
    wt.cell(5, 1, "快取輸入價"); wt.cell(5, 2, "IF_PriceCached_<層級>"); wt.cell(5, 6, "US$/百萬 token")
    wt.cell(6, 1, "輸出價"); wt.cell(6, 2, "IF_PriceOut_<層級>"); wt.cell(6, 6, "US$/百萬 token")
    wt.cell(7, 1, "全成本（GB300 基準；對照下限）"); wt.cell(7, 2, "IF_FullCostDefault_<層級>[GB300 NVL72, 基準]"); wt.cell(7, 6, "US$/百萬 token")
    for j, t in enumerate(TKT):
        wt.cell(4, 3 + j, tkv(f"IF_PriceFresh_{t}")); wt.cell(5, 3 + j, tkv(f"IF_PriceCached_{t}")); wt.cell(6, 3 + j, tkv(f"IF_PriceOut_{t}"))
        wt.cell(7, 3 + j, tkv(f"IF_FullCostDefault_{t}")["GB300 NVL72"]["基準"])
    wt.cell(8, 1, "任務 3（單代理工具迴圈；P）每次嘗試：新鮮／快取／decode token"); wt.cell(8, 2, "IF_TaskTokFresh／Cached／Dec [3]")
    wt.cell(8, 3, tkv("IF_TaskTokFresh")[2]); wt.cell(8, 4, tkv("IF_TaskTokCached")[2]); wt.cell(8, 5, tkv("IF_TaskTokDec")[2]); wt.cell(8, 6, "token")
    wt.cell(9, 1, "任務 2（推理聊天；U）每次嘗試：新鮮／快取／decode token"); wt.cell(9, 2, "IF_TaskTokFresh／Cached／Dec [2]")
    wt.cell(9, 3, tkv("IF_TaskTokFresh")[1]); wt.cell(9, 4, tkv("IF_TaskTokCached")[1]); wt.cell(9, 5, tkv("IF_TaskTokDec")[1]); wt.cell(9, 6, "token")
    wt.cell(10, 1, "成功率（任務 3；僅 Terra 有，套到所有層級＝Analogy）"); wt.cell(10, 2, "IF_TaskSucc_Terra[3]"); wt.cell(10, 3, tkv("IF_TaskSucc_Terra")[2]); wt.cell(10, 6, "比例")
    wt.cell(11, 1, "成功率（任務 2；同上）"); wt.cell(11, 2, "IF_TaskSucc_Terra[2]"); wt.cell(11, 3, tkv("IF_TaskSucc_Terra")[1]); wt.cell(11, 6, "比例")
    wt.cell(13, 1, "每成功任務推論成本，市場價（任務 3，未乘 ovh）"); wt.cell(13, 6, "US$/次")
    wt.cell(14, 1, "每成功任務推論成本，市場價（任務 2，未乘 ovh）"); wt.cell(14, 6, "US$/次")
    wt.cell(15, 1, "每成功任務推論成本，全成本對照（任務 3；以總 token × 全成本單價）"); wt.cell(15, 6, "US$/次")
    wt.cell(16, 1, "每成功任務推論成本，全成本對照（任務 2）"); wt.cell(16, 6, "US$/次")
    for j in range(3):
        L = CL(3 + j)
        wt[f"{L}13"] = f"=($C$8*{L}4+$D$8*{L}5+$E$8*{L}6)/1000000/$C$10"
        wt[f"{L}14"] = f"=($C$9*{L}4+$D$9*{L}5+$E$9*{L}6)/1000000/$C$11"
        wt[f"{L}15"] = f"=($C$8+$D$8+$E$8)*{L}7/1000000/$C$10"
        wt[f"{L}16"] = f"=($C$9+$D$9+$E$9)*{L}7/1000000/$C$11"
    wt.cell(18, 1, "P 取用層級（P_tier）：市場價每成功任務推論成本"); wt["C18"] = "=INDEX(C13:E13,P_tier)"; wt.cell(18, 6, "US$/次")
    wt.cell(19, 1, "P 取用層級：全成本對照"); wt["C19"] = "=INDEX(C15:E15,P_tier)"; wt.cell(19, 6, "US$/次")
    wt.cell(20, 1, "U 取用層級（U_tier）：市場價每成功任務推論成本"); wt["C20"] = "=INDEX(C14:E14,U_tier)"; wt.cell(20, 6, "US$/次")
    wt.cell(21, 1, "U 取用層級：全成本對照"); wt["C21"] = "=INDEX(C16:E16,U_tier)"; wt.cell(21, 6, "US$/次")
    wt.column_dimensions["A"].width = 62; wt.column_dimensions["B"].width = 42
    bname(wb, "tk_cps", "TK!$C$18"); bname(wb, "tk_cps_u", "TK!$C$20")
    RW = {}
    for sh, sc in (("PL", "B"), ("PL_A", "A"), ("PL_C", "C")):
        RW[sh] = scenario(wb, S[sh], sc)
    VR = valuation(wb, S, RW)
    global RW_REV, RW_RC
    RW_REV = revdcf(wb, S["RevDCF"], RW["PL"], VR)
    RW_RC = recon(wb, S["Recon"], RW["PL"], VR)
    sensitivity(wb, S["Sens"], VR, sens, fp, rec_tp, build_id)
    readme(wb, S["README"], RW, VR, build_id, sens)
    relhist(wb, S["RelHist"])
    sources(S["Sources"])
    wb._rw = RW; wb._vr = VR; wb._inrow = INROW
    wb._scan = excel_safe(wb)
    if wb._scan['bad_names']: raise SystemExit('定義名稱像儲存格位址：' + str(wb._scan['bad_names']))
    return wb


# ====================================================================== 情境頁
def scenario(wb, ws, sc):
    """寫一個情境（sc＝A／B／C）的完整損益、現金流、DCF。回傳 {key: 列}。欄 C..K＝FY2024..FY2032；L＝說明；M＝FY2026 Q4 預測；N＝FY2026 前九個月實績。"""
    ws["A1"] = f"{ws.title} — 情境 {sc}（{ {'A':'樂觀','B':'基準','C':'保守'}[sc] }）：命題模組 P（按防護範圍計價）與 U（按用量計價）→ 營收線 → 損益表 → 現金流 → DCF（US$M，會計年度＝曆年）"
    ws["A2"] = "FY2024A–FY2025A＝實績（Hist 頁）；FY2026E＝前九個月實績（欄 N）＋Q4 預測（欄 M）；FY2027E–FY2032E＝預測；延伸期 FY2033–FY2037 見「七b、延伸期」區塊（欄 C..G，G13b）。分化只在 AI 相關驅動（代理身分、模組加購、價格侵蝕、分析次數、代理工作負載乘數、轉售加成）；單位數與核心用量基礎成長三情境相同。"
    spec = []
    def R(key, label, unit="US$M", h=None, f=None, fmt="#,##0.0", note="", m=None, n=None, bold=False):
        spec.append(dict(key=key, label=label, unit=unit, h=h, f=f, fmt=fmt, note=note, m=m, n=n, bold=bold))
    def HD(t): spec.append(dict(key=None, label=t, hdr=True))
    HD("年度")
    R("yr", "會計年度（FY＝曆年，年底 12 月 31 日）", "年", [2024, 2025, 2026], None, "0")
    R("tt", "距 FY2026 年數", "年", ["=[yr]-2026"] * 3, "=[yr]-2026", "0")
    HD("一、營收（官方只揭露單一應報導分部的合併營收；下兩列為模型子列，比例為 Assumed）")
    R("rev", "合併營收（單一應報導分部）", "US$M", ["=h_rev_24", "=h_rev_25", "=$N[rev]+$M[rev]"], "=[revc]+[ccr]", "#,##0.0", "FY2026E＝前九個月實績＋Q4 預測；FY2027 起＝核心營收＋合約營收", m="=rev_q4py*(1+q4_g)", n="=h_9m26_rev", bold=True)
    R("revc", "核心營收（不含 CPU 運算合約）", "US$M", ["=h_rev_24", "=h_rev_25", "=[rev]"], "=[revP]+[revU]", "#,##0.0", "所有以營收為基礎的比率（股票薪酬、折舊、資本支出、營運資金）都用核心營收", m="=[rev]")
    R("ccr", "CPU 運算合約營收", "US$M", [0, 0, 0], "=cc_on*IF([yr]=2027,cc_r27,cc_ry)", "#,##0.0", "FY2034 剩餘金額見八、DCF 彙總", m="=0")
    R("revP", "防護範圍訂閱型營收（模型子列；P）", "US$M", [None, None, "=(1-us)*[rev]"], "=[U]*[Rper]", "#,##0.0", "FY2026E＝合併營收 ×（1 − 用量占比）；Assumed 比例")
    R("revU", "用量型營收（模型子列；開發者平台與代理流量；U）", "US$M", [None, None, "=us*[rev]"], "=[B]*(1+[ww]-[uee]+[jj]*[cpsU]*(1+[mkk]))", "#,##0.0", "FY2026E＝合併營收 × 用量占比（Assumed）")
    R("chk1", "檢查：防護範圍訂閱型＋用量型＋合約營收－合併營收", "US$M", [None, None, "=[revP]+[revU]+[ccr]-[rev]"], "=[revP]+[revU]+[ccr]-[rev]", "0.0")
    HD("二、命題模組 P：按防護範圍計價（防護範圍營收 ＝ 受保護單位 × 每單位營收）")
    R("nn", "受保護代理身分數（每 1 個 AI 前單位）", "個", [None, None, "=P_n26"], "=P_n26+(n32_%s-P_n26)*[tt]/6" % sc, "0.000")
    R("mm", "模組加購 ÷ R0", "%", [None, None, "=P_m26"], "=P_m26+(m32_%s-P_m26)*[tt]/6" % sc, "0.0%")
    R("ee", "AI 原生競爭價格侵蝕", "%", [None, None, "=P_e26"], "=P_e26+(e32_%s-P_e26)*[tt]/6" % sc, "0.0%")
    R("kk", "AI 資安分析次數（每單位每年）", "次/年", [None, None, "=P_k26"], "=P_k26+(k32_%s-P_k26)*[tt]/6" % sc, "#,##0.0")
    R("R0", "AI 前單位營收 R0（＝模組數 × 每模組單價）", "US$", [None, None, "=P_mod*P_px"], "=P_mod*P_px", "#,##0.00")
    R("Rper", "每單位營收（R0 × (1 − 侵蝕 ＋ 加購 ＋ 代理身分數 × 代理單價比)）", "US$", [None, None, "=[R0]*(1-[ee]+[mm]+[nn]*P_rho)"], "=[R0]*(1-[ee]+[mm]+[nn]*P_rho)", "#,##0.00")
    R("gu", "受保護單位數年增", "%", None, "=gu_27+(gu_32-gu_27)*([yr]-2027)/5", "0.0%")
    R("U", "受保護單位數（百萬；由 FY2026E 防護範圍營收與 Assumed 每單位營收反推）", "百萬", [None, None, "=[revP]/[Rper]"], "=[U-1]*(1+[gu])*(1-IF([yr]=2028,tail_dist,0))", "#,##0.0", "絕對值依賴 Assumed 的 R0，只用比例")
    R("cps", "每次成功分析推論成本（P；市場價；含工作負載係數與年路徑）", "US$/次", [None, None, "=tk_cps*ovh"], "=tk_cps*ovh*((1+g_px)*(1+g_tok))^[tt]", "0.0000", "只讀 Tokenomics 快照（TK 頁）")
    R("incr_u", "每單位 AI 營收增量（相對 FY2026）", "US$", [None, None, "=0"], "=[R0]*(([nn]-$E[nn])*P_rho+([mm]-$E[mm]))", "#,##0.0000")
    R("eros_u", "每單位定價侵蝕（相對 FY2026）", "US$", [None, None, "=0"], "=[R0]*([ee]-$E[ee])", "#,##0.0000")
    R("dinf_u", "每單位推論成本增量（相對 FY2026）", "US$", [None, None, "=0"], "=[kk]*[cps]-$E[kk]*$E[cps]", "#,##0.0000")
    R("incrP", "P：AI 營收增量（代理身分＋模組加購；相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[incr_u]", "#,##0.0")
    R("erosP", "P：定價侵蝕（相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[eros_u]", "#,##0.0")
    R("dinfP", "P：推論成本增量（市場價；相對 FY2026）", "US$M", [None, None, "=0"], "=[U]*[dinf_u]", "#,##0.0")
    HD("三、命題模組 U：按用量計價（開發者平台 Workers／AI 推論與代理流量；營收 ＝ 核心用量基礎 ×（1 ＋ 代理乘數 − 被替代 ＋ 轉售））")
    R("gb", "核心用量基礎年增（不含代理乘數）", "%", None, "=gb_27+(gb_32-gb_27)*([yr]-2027)/5", "0.0%")
    R("ww", "代理工作負載乘數（占 AI 前用量）", "比例", [None, None, "=U_w26"], "=U_w26+(w32_%s-U_w26)*[tt]/6" % sc, "0.0%")
    R("uee", "工作負載被替代", "比例", [None, None, "=U_e26"], "=U_e26+(ue32_%s-U_e26)*[tt]/6" % sc, "0.0%")
    R("jj", "AI 功能呼叫數（每 1 美元 AI 前用量）", "次/$", [None, None, "=U_j26"], "=U_j26+(U_j32-U_j26)*[tt]/6", "0.00")
    R("mkk", "AI 推論轉售加成（售價÷推論成本−1）", "比例", [None, None, "=mk_B"], "=mk_B+(mk_%s-mk_B)*[tt]/6" % sc, "0.0%", "FY2026 取基準值，三情境相同")
    R("cpsU", "每次成功任務推論成本（U；市場價；含工作負載係數與年路徑）", "US$/次", [None, None, "=tk_cps_u*ovh"], "=tk_cps_u*ovh*((1+g_px)*(1+g_tok))^[tt]", "0.0000", "只讀 Tokenomics 快照（TK 頁；任務 2）")
    R("B", "核心用量基礎（AI 前用量，US$M；FY2026E 由用量型營收反推）", "US$M", [None, None, "=[revU]/(1+[ww]-[uee]+[jj]*[cpsU]*(1+[mkk]))"], "=[B-1]*(1+[gb])", "#,##0.0", "絕對值依賴 Assumed 的用量占比")
    R("rsl", "U：其中推論轉售營收增量（相對 FY2026；成本只計推論成本，不再套核心費用率）", "US$M", [None, None, "=0"], "=[B]*([jj]*[cpsU]*(1+[mkk])-$E[jj]*$E[cpsU]*(1+$E[mkk]))", "#,##0.0")
    R("incrU", "U：AI 營收增量（代理乘數＋轉售；相對 FY2026）", "US$M", [None, None, "=0"], "=[B]*([ww]-$E[ww])+[rsl]", "#,##0.0")
    R("erosU", "U：工作負載被替代（相對 FY2026）", "US$M", [None, None, "=0"], "=[B]*([uee]-$E[uee])", "#,##0.0")
    R("dinfU", "U：推論成本增量（市場價；相對 FY2026）", "US$M", [None, None, "=0"], "=[B]*([jj]*[cpsU]-$E[jj]*$E[cpsU])", "#,##0.0")
    HD("四、AI 淨效果（P＋U）")
    R("incr", "AI 營收增量（代理身分、模組加購、代理乘數、轉售；相對 FY2026）", "US$M", [None, None, "=0"], "=[incrP]+[incrU]", "#,##0.0")
    R("eros", "定價侵蝕與工作負載被替代（相對 FY2026）", "US$M", [None, None, "=0"], "=[erosP]+[erosU]", "#,##0.0")
    R("dinf", "推論成本增量（市場價；相對 FY2026）", "US$M", [None, None, "=0"], "=[dinfP]+[dinfU]", "#,##0.0")
    R("ainet", "AI 淨效果（增量 − 侵蝕 − 推論成本）", "US$M", [None, None, "=0"], "=[incr]-[eros]-[dinf]", "#,##0.0", bold=True)
    R("infsh", "推論成本增量 ÷ 營業成本", "%", None, None, "0.000%")
    R("infsh2", "推論成本增量（全成本對照，模型商自做的下限）÷ 營業成本", "%", None, None, "0.000%", "以任務成本比例縮放，不另估 token 價格")
    HD("五、損益鏈（Non-GAAP → GAAP）")
    R("nmeff", "核心 Non-GAAP 營業利益率（nm_st 起點＋調整＋每年改善）", "%", None, "=nm_st+nm_adj+nm_up*[tt]", "0.0%")
    R("ngcost", "Non-GAAP 營業成本與費用（(1 − 核心率) × (營收＋定價侵蝕 − 轉售營收增量) ＋ 推論成本增量）", "US$M", None, "=(1-[nmeff])*([revc]+[eros]-[rsl])+[dinf]+[ccr]-[ccn]", "#,##0.0", "價格侵蝕不減成本；轉售營收只承擔推論成本")
    R("ccn", "合約營業利益（已扣折舊與機房成本）", "US$M", [0, 0, 0], "=cc_m*[ccr]", "#,##0.0", "In 頁 cc_m；公司未揭露", m="=0")
    R("ngebit", "Non-GAAP 營業利益", "US$M", ["=h_ngebit_24", "=h_ngebit_25", "=$N[ngebit]+$M[ngebit]"], "=[rev]-[ngcost]", "#,##0.0", bold=True, m="=[rev]*nm_q4", n="=h_9m26_ngebit")
    R("ngm", "Non-GAAP 營業利益率", "%", ["=[ngebit]/[rev]"] * 3, "=[ngebit]/[rev]", "0.0%", m="=[ngebit]/[rev]")
    R("sbcx", "股票薪酬＋雇主薪資稅（公司調節項口徑；銜接 GAAP 損益鏈，不是 G14 的股票薪酬口徑）", "US$M", ["=h_sbc_24", "=h_sbc_25", "=$N[sbcx]+$M[sbcx]"], "=[revc]*(MAX(0,sbc_pct-sbc_dn*[tt])+ptax)", "#,##0.0", m="=[rev]*(sbc_q4+ptax)", n="=h_9m26_sbc")
    R("ptxx", "雇主薪資稅（現金費用；Non-GAAP 營業利益已排除這筆，在 Non-GAAP 之外扣除）", "US$M", ["=h_ptx_24", "=h_ptx_25", "=ptax*[rev]"], "=ptax*[revc]", "#,##0.0", "FY2024–FY2025 為實績（調節項減現金流量表）；FY2026E 起＝ptax×營收（9M 2026 的兩口徑差受重組股票薪酬干擾，不拆）", m="=ptax*[rev]")
    R("sbcc2", "股票薪酬（現金流量表口徑，不含雇主薪資稅；＝上上列減上列）", "US$M", ["=h_sbcc_24", "=h_sbcc_25", "=[sbcx]-[ptxx]"], "=[sbcx]-[ptxx]", "#,##0.0", m="=[sbcx]-[ptxx]")
    R("sbcp", "股票薪酬（現金流量表口徑）占核心營收", "%", ["=[sbcc2]/[rev]"] * 3, "=[sbcc2]/[revc]", "0.0%", "G14：歷史列、明確期預測列與 In 頁 sbc_term 同一口徑；明確期每年看得到；延伸期 FY2033–FY2037 見下方「延伸期」區塊（G13b）", m="=[sbcc2]/[rev]")
    R("bal", "收購無形資產餘額（年底）", "US$M", [None, None, "=h_q326_intang-$M[amortx]"], "=[bal-1]-[amortx]", "#,##0.0")
    R("amortx", "收購無形資產攤銷", "US$M", ["=h_amort_24", "=h_amort_25", "=$N[amortx]+$M[amortx]"], "=MIN(amort_run,[bal-1])", "#,##0.0", m="=MIN(amort_run/4,h_q326_intang)", n="=h_9m26_amort")
    R("rsx", "重組費用", "US$M", [0, 0, "=$N[rsx]+$M[rsx]"], "=0", "#,##0.0", "2026-05 計畫，預估總費用上限 165", m="=rs_q4", n="=h_9m26_restr")
    R("othax", "其他非 GAAP 調節項（併購、法律、租賃減損）", "US$M", ["=h_othadj_24", "=h_othadj_25", "=$N[othax]+$M[othax]"], "=0", "#,##0.0", m="=otha_q4", n="=h_9m26_othadj")
    R("ebitg", "GAAP EBIT（Non-GAAP 營業利益 − 股票薪酬 − 攤銷 − 重組 − 其他調節）", "US$M", ["=h_ebit_24", "=h_ebit_25", "=[ngebit]-[sbcx]-[amortx]-[rsx]-[othax]"], "=[ngebit]-[sbcx]-[amortx]-[rsx]-[othax]", "#,##0.0", m="=[ngebit]-[sbcx]-[amortx]-[rsx]-[othax]", n="=h_9m26_ebit")
    R("chk5", "檢查：GAAP EBIT 調節－公司揭露 GAAP 營業損益", "US$M", ["=[ngebit]-[sbcx]-[amortx]-[rsx]-[othax]-[ebitg]", "=[ngebit]-[sbcx]-[amortx]-[rsx]-[othax]-[ebitg]", "=[ebitg]-$N[ebitg]-$M[ebitg]"], None, "0.0", "FY2026E 為九個月實績加 Q4 預測的一致性核對")
    R("othx", "其他收入（淨額：利息收入、利息費用、其他）", "US$M", ["=h_pti_24-h_ebit_24", "=h_pti_25-h_ebit_25", "=$N[othx]+$M[othx]"], "=ysd*[cash-1]-ie", "#,##0.0", "預測＝收益率 × 期初現金與投資 − 利息費用", m="=(ysd*cash_0-ie)/4", n="=h_9m26_intinc+h_9m26_intexp+h_9m26_oth")
    R("ptix", "稅前損益", "US$M", ["=h_pti_24", "=h_pti_25", "=[ebitg]+[othx]"], "=[ebitg]+[othx]", "#,##0.0", m="=[ebitg]+[othx]", n="=h_9m26_pti")
    R("taxx", "所得稅", "US$M", ["=h_tax_24", "=h_tax_25", "=$N[taxx]+$M[taxx]"], "=IF([ptix]>0,MAX(tax_floor,tax_g*[ptix]),tax_floor)", "#,##0.0", m="=IF([ptix]>0,tax_g*[ptix],tax_floor/4)", n="=h_9m26_tax")
    R("nix", "稅後淨損益（GAAP）", "US$M", ["=h_ni_24", "=h_ni_25", "=[ptix]-[taxx]"], "=[ptix]-[taxx]", "#,##0.0", bold=True, m="=[ptix]-[taxx]", n="=h_9m26_ni")
    R("pxb", "買回價（現價以 ke 推算）", "US$", None, "=px*(1+ke)^[tt]", "#,##0.00")
    R("shend", "非 GAAP 稀釋股數（期末水準）", "百萬股", [None, None, "=sh_q3"], "=[shend-1]*(1+dil)-bb/[pxb]", "#,##0.0")
    R("shavg", "非 GAAP 稀釋加權股數", "百萬股", ["=h_ngsh_24", "=h_ngsh_25", "=0.75*h_9m26_ngsh+0.25*sh_q3"], "=([shend-1]+[shend])/2", "#,##0.0")
    R("shbend", "基本股數（期末水準）", "百萬股", [None, None, "=sh_out"], "=[shbend-1]*(1+dil)-bb/[pxb]", "#,##0.0")
    R("shbavg", "基本加權股數", "百萬股", ["=h_shb_24", "=h_shb_25", "=0.75*h_9m26_shb+0.25*sh_out"], "=([shbend-1]+[shbend])/2", "#,##0.0")
    R("epsx", "GAAP EPS（淨損時基本＝稀釋）", "US$", ["=h_eps_24", "=h_eps_25", "=[nix]/[shbavg]"], "=[nix]/[shbavg]", "0.00")
    R("ngni", "Non-GAAP 淨利（(Non-GAAP 營業利益＋其他收入) × (1 − 稅率)）", "US$M", ["=h_ngni_24", "=h_ngni_25", "=$N[ngni]+$M[ngni]"], "=([ngebit]+[othx])*(1-tax_ng)", "#,##0.0", m="=([ngebit]+[othx])*(1-tax_ng)", n="=h_9m26_ngni")
    R("ngeps", "Non-GAAP 稀釋 EPS", "US$", ["=h_ngeps_24", "=h_ngeps_25", "=[ngni]/[shavg]"], "=[ngni]/[shavg]", "0.00", bold=True)
    HD("六、現金流（公司 FCF 定義：營業現金流 − 購置 − 資本化軟體；股票薪酬不扣）")
    R("ccd", "合約設備折舊（資本支出 × 當年營收 ÷ 合約總額，約七年）", "US$M", [0, 0, 0], "=cc_on*cc_cx*[ccr]/cc_tot", "#,##0.0", m="=0")
    R("ccx", "合約資本支出", "US$M", [0, 0, "=$M[ccx]"], "=cc_on*cc_cx*IF([yr]=2027,0.5,0)", "#,##0.0", "2026 年第四季約一半，2027 上半年約 40%、第三季約 10%", m="=cc_on*cc_cx*0.5")
    R("dax", "折舊與攤銷", "US$M", ["=h_da_24", "=h_da_25", "=$N[dax]+$M[dax]"], "=dep_pct*[revc]+[amortx]+[ccd]", "#,##0.0", m="=dep_pct*[rev]+[amortx]", n="=h_9m26_da")
    R("cxx", "資本支出（購置＋資本化內部使用軟體）", "US$M", ["=h_cx_24+h_capsw_24", "=h_cx_25+h_capsw_25", "=$N[cxx]+$M[cxx]"], "=cx_pct*[revc]+[ccx]", "#,##0.0", m="=cx_pct*[rev]+[ccx]", n="=h_9m26_cx+h_9m26_capsw")
    R("nwc", "營運資金淨流入（含遞延收入）", "US$M", ["=h_nwc_24", "=h_nwc_25", "=$N[nwc]+$M[nwc]"], "=nwc_r*([revc]-[revc-1])", "#,##0.0", m="=nwc_r*([rev]-rev_q4py)", n="=h_9m26_nwc")
    R("cfo", "營業活動現金流（淨損益＋股票薪酬現金流量表口徑＋折舊攤銷＋營運資金淨流入）", "US$M", ["=h_ocf_24", "=h_ocf_25", "=$N[cfo]+$M[cfo]"], "=[nix]+[sbcx]*sbc_nc+[dax]+[nwc]", "#,##0.0", m="=[nix]+[sbcx]*sbc_nc+[dax]+[nwc]", n="=h_9m26_ocf")
    R("fcf", "自由現金流（公司定義；扣股利前；本公司無股利）", "US$M", ["=[cfo]-[cxx]"] * 3, "=[cfo]-[cxx]", "#,##0.0", bold=True, m="=[cfo]-[cxx]", n="=[cfo]-[cxx]")
    R("fcfm", "自由現金流率", "%", ["=[fcf]/[rev]"] * 3, "=[fcf]/[rev]", "0.0%")
    R("cash", "現金與可供出售證券（年底；扣買回）", "US$M", [None, "=h_cashinv_25", "=cash_0+$M[fcf]"], "=[cash-1]+[fcf]-bb", "#,##0.0", "FY2026E＝2026-09-30 餘額加 Q4 自由現金流")
    HD("七、FCFF DCF（標準規格：NOPAT＋折舊攤銷 − 資本支出 ＋ 營運資金淨流入；期中折現；評價日 2026-09-30，FY2026 Q4 單獨一欄 M）")
    R("taxc", "DCF 現金稅率（正 EBIT 才課稅，損失年度不認列稅盾）", "%", None, "=tax_c0+(tax_T-tax_c0)*([yr]-2027)/5", "0.0%", m="=tax_c0")
    R("nopat", "NOPAT（GAAP EBIT − 正 EBIT × 現金稅率；股票薪酬不加回）", "US$M", None, "=[ebitg]-MAX(0,[ebitg])*[taxc]", "#,##0.0", m="=[ebitg]-MAX(0,[ebitg])*[taxc]")
    R("fcff", "FCFF（無槓桿自由現金流）", "US$M", None, "=[nopat]+[dax]-[cxx]+[nwc]", "#,##0.0", bold=True, m="=[nopat]+[dax]-[cxx]+[nwc]")
    R("dfm", "期中折現因子（自評價日起；FY2027＝0.75 年）", "x", None, "=1/(1+wacc)^([tt]-0.25)", "0.0000", m="=1/(1+wacc)^0.125")
    R("pv", "FCFF 現值", "US$M", None, "=[fcff]*[dfm]", "#,##0.0", m="=[fcff]*[dfm]")
    R("ccf", "其中合約 FCFF（營業利益 ×（1 − 現金稅率）＋折舊 − 資本支出）", "US$M", None, "=[ccn]*(1-[taxc])+[ccd]-[ccx]", "#,##0.0", "已含在上列 FCFF；單列是為了算合約現值", m="=-[ccx]")
    R("fcffs", "FCFF（股票薪酬加回〔現金流量表口徑；雇主薪資稅是現金費用，不加回〕；只作對照）", "US$M", None, "=[fcff]+[sbcc2]", "#,##0.0", m="=[fcff]+[sbcc2]")
    R("pvs", "FCFF 現值（股票薪酬加回；只作對照）", "US$M", None, "=[fcffs]*[dfm]", "#,##0.0", m="=[fcffs]*[dfm]")
    R("dslope", "核心率每 1 單位變動對稅後 EBIT 的傳導（正 EBIT ＝ 1 − 現金稅率；否則 1；反向 DCF 用）", "x", None, "=IF([ebitg]>0,1-[taxc],1)", "0.000")
    rows = {}; r = 4
    for s in spec:
        if s.get("hdr"): r += 1; s["row"] = r; r += 1; continue
        s["row"] = r; rows[s["key"]] = r; r += 1
    # ---- 延伸期區塊（G13b）：FY2033–FY2037，欄 C..G；全部引用上方明確期列（FY2032＝欄 K）
    XR = {}
    ext_hdr = r + 1
    r = ext_hdr + 2
    XSPEC = [
        ("x_k", "延伸期第 k 年", "年", "0"),
        ("x_g", "營收年增（FY2032 年增線性收斂到永續成長率 g）", "%", "0.0%"),
        ("x_rev", "營收（延伸期）", "US$M", "#,##0.0"),
        ("x_s", "股票薪酬（現金流量表口徑）占營收（FY2032 占比向 In 頁 sbc_term 線性收斂；sbc_conv＝0 時維持 FY2032 占比）", "%", "0.0%"),
        ("x_sbc", "股票薪酬（現金流量表口徑）", "US$M", "#,##0.0"),
        ("x_ebit", "EBIT（GAAP 口徑，與終端年 EBIT 同：Non-GAAP 營業利益 − 股票薪酬 − 雇主薪資稅，排除收購無形資產攤銷與一次性；Non-GAAP 利益率鎖在 FY2032 水準〔Assumed〕，雇主稅占營收維持 ptax，股票薪酬占比下降部分 ×(1 − sbc_cash) 變成利益）", "US$M", "#,##0.0"),
        ("x_ebm", "EBIT 利益率（GAAP 營業利益率，延伸期口徑）", "%", "0.0%"),
        ("x_ngm", "隱含 Non-GAAP 營業利益率（EBIT 利益率 ＋ 股票薪酬占營收〔現金流量表口徑〕＋ 雇主薪資稅占營收）", "%", "0.0%"),
        ("x_tax", "現金稅率（沿用 FY2032 終端年現金稅率）", "%", "0.0%"),
        ("x_nopat", "NOPAT（EBIT − 正 EBIT × 現金稅率；EBIT 為負不計稅盾）", "US$M", "#,##0.0"),
        ("x_da", "折舊（占營收比率不變；不含收購無形資產攤銷）", "US$M", "#,##0.0"),
        ("x_cx", "資本支出（占營收比率由 FY2032 比率 c32 線性走到 FY2037 目標 c37；ext_cx＝0 時維持 c32）", "US$M", "#,##0.0"),
        ("x_cxr", "資本支出占營收", "%", "0.0%"),
        ("x_nwc", "營運資金淨流入（比率 × 營收增量）", "US$M", "#,##0.0"),
        ("x_fcff", "FCFF（NOPAT ＋ 折舊 − 資本支出 ＋ 營運資金淨流入）", "US$M", "#,##0.0"),
        ("x_t", "折現年數（期中慣例：FY2032 的 5.75 年 ＋ k；現金流量以期中折現，只有永續價值用年底）", "年", "0.00"),
        ("x_df", "折現因子", "x", "0.0000"),
        ("x_pv", "FCFF 現值", "US$M", "#,##0.0"),
        ("x_fcffs", "FCFF（股票薪酬加回；只作對照；加回額＝收斂後占比 × 營收）", "US$M", "#,##0.0"),
        ("x_pvs", "FCFF 現值（股票薪酬加回；只作對照）", "US$M", "#,##0.0"),
        ("x_dsl", "核心率每 1 單位變動對稅後 EBIT 的傳導（正 EBIT ＝ 1 − 現金稅率；否則 1；反向 DCF 用）", "x", "0.000"),
        ("x_c37", "FY2037 資本支出占營收目標 c37＝d32 ＋ w37 ＋（g ÷ RONIC）× MAX(0, NOPAT37) ÷ 營收37（只在欄 C）", "%", "0.0%"),
        ("x_fn", "FCFF ÷ NOPAT（NOPAT 為正時；c37 規則下 FY2037 ＝ 1 − g ÷ RONIC）", "x", "0.000"),
    ]
    for key, lab, u, fm in XSPEC:
        XR[key] = r; r += 1
    scal_start = r + 1
    sc_rows = {}
    scal = [
        ("ebitn", "終端年 EBIT（FY2032 Non-GAAP 營業利益 − 股票薪酬與雇主薪資稅；排除收購無形資產攤銷與一次性）", "US$M", "=K{ngebit}-K{ccn}-K{sbcx}"),
        ("ebitT", "永續價值基準年 EBIT（ext_on＝1：FY2037 延伸期 EBIT；＝0：上列 FY2032 終端年 EBIT）", "US$M", "=IF(ext_on=1,G{x_ebit},C{ebitn})"),
        ("nopat33", "終端年 NOPAT（ext_on＝1：FY2038＝FY2037 EBIT × (1＋g) × (1 − 現金稅率)；＝0：FY2033＝FY2032 終端年 EBIT × (1＋g) × (1 − 現金稅率)）", "US$M", "=C{ebitT}*(1+g)*(1-K{taxc})"),
        ("ronic", "RONIC（預設＝WACC）", "%", "=wacc+ronic_x"),
        ("tv", "永續價值（ext_on＝1：FY2037 年底；＝0：FY2032 年底）", "US$M", "=IF(tv_alt=1,IF(ext_on=1,G{x_fcff},K{fcff}-K{ccf})*(1+g)/(wacc-g),C{nopat33}*(1-g/C{ronic})/(wacc-g))"),
        ("tvt", "永續價值折現年數（G14：視為最後一個預測年度年底的價值：FY2032 年底 6.25 年；ext_on＝1 為 FY2037 年底 11.25 年；In 頁 tv_mid＝1 為前一版期中慣例 5.75／10.75）", "年", "=K{tt}+0.25-0.5*tv_mid+5*ext_on"),
        ("pvtv", "永續價值現值（自評價日起折上列年數；預設年底慣例 6.25／11.25 年）", "US$M", "=C{tv}/(1+wacc)^C{tvt}"),
        ("pvx", "明確期 FCFF 現值合計（FY2026 Q4 ＋ FY2027–FY2032）", "US$M", "=M{pv}+SUM(F{pv}:K{pv})"),
        ("pvext", "延伸期 FCFF 現值（FY2033–FY2037；ext_on＝0 時為 0）", "US$M", "=IF(ext_on=1,SUM(C{x_pv}:G{x_pv}),0)"),
        ("cct", "合約 FY2033–FY2034 現值（FY2033 全年、FY2034 剩餘金額；期中折現；稅率同 FY2032）", "US$M", "=cc_on*(cc_m*(1-K{taxc})+cc_cx/cc_tot)*(cc_ry/(1+wacc)^6.75+(cc_tot-cc_r27-6*cc_ry)/(1+wacc)^7.75)"),
        ("ccpv", "其中合約現值合計（已含在 EV；同業法只加這一項）", "US$M", "=M{ccf}*M{dfm}+SUMPRODUCT(F{ccf}:K{ccf},F{dfm}:K{dfm})+C{cct}"),
        ("ev", "企業價值 EV", "US$M", "=C{pvx}+C{pvext}+C{pvtv}+C{cct}"),
        ("ncash", "淨現金（現金與可供出售證券 − 可轉債本金；2026-09-30）", "US$M", "=cash_0-debt_p"),
        ("eqv", "股權價值", "US$M", "=C{ev}+C{ncash}"),
        ("shv", "評價日股數（流通股＋RSU＋PSU［基準 0］＋選擇權淨股數〔庫藏股法；績效選擇權基準 0〕）", "百萬股", "=sh_out+rsu+psu+(opt_n+opt_perf)*MAX(0,1-opt_k/px)"),
        ("vps", "每股價值（評價日 2026-09-30）", "US$", "=C{eqv}/C{shv}"),
        ("evf", "加權用企業價值 EV（下限 0：MAX(0, EV)；G9 第 1 條，預設、可撤回；原始讀數見上方 EV 列）", "US$M", "=IF(ev_floor=1,MAX(0,C{ev}),C{ev})"),
        ("vpsf", "加權用每股價值（評價日；以加權用 EV 計：(MAX(0, EV)＋淨現金)÷股數；進 DCF 目標價）", "US$", "=(C{evf}+C{ncash})/C{shv}"),
        ("roll", "推到目標時點的倍數（ke，自評價日起）", "x", "=(1+ke)^((tp_date-val_date)/365)"),
        ("tpdcf", "DCF 目標價（目標時點；負值取 0）", "US$", "=MAX(0,C{vpsf}*C{roll})"),
        ("ebitns", "終端年 EBIT（股票薪酬加回；對照；ext_on＝1 為 FY2037 EBIT ＋ 該年股票薪酬；現金流量表口徑）", "US$M", "=IF(ext_on=1,G{x_ebit}+G{x_sbc},C{ebitn}+K{sbcc2})"),
        ("nopat33s", "終端年 NOPAT（股票薪酬加回；對照）", "US$M", "=C{ebitns}*(1+g)*(1-K{taxc})"),
        ("tvs", "永續價值（股票薪酬加回；對照）", "US$M", "=IF(tv_alt=1,IF(ext_on=1,G{x_fcffs},K{fcffs}-K{ccf})*(1+g)/(wacc-g),C{nopat33s}*(1-g/C{ronic})/(wacc-g))"),
        ("evsb", "企業價值 EV（股票薪酬加回；對照）", "US$M", "=M{pvs}+SUM(F{pvs}:K{pvs})+IF(ext_on=1,SUM(C{x_pvs}:G{x_pvs}),0)+C{tvs}/(1+wacc)^C{tvt}+C{cct}"),
        ("vpss", "每股價值（股票薪酬加回；評價日；對照）", "US$", "=(C{evsb}+C{ncash})/C{shv}"),
        ("tpdcfs", "DCF（股票薪酬加回）目標價（目標時點；對照，不進加權目標價）", "US$", "=MAX(0,C{vpss}*C{roll})"),
        ("tvsh", "永續價值占 EV", "%", '=IF(C{ev}>0,C{pvtv}/C{ev},"N/M")'),
        ("ttmt", "目標時點 TTM 核心營收（FY2026 ＋ 目標日距 FY2026 年底的比例 × FY2027 增量）", "US$M", "=E{rev}+MIN(1,MAX(0,(tp_date-DATE(2026,12,31))/365))*(F{revc}-E{revc})"),
        ("tpcmp", "Comparable 目標價（同業中位 P/S × 歷史相對倍數 × 目標時點 TTM 核心營收，÷ 目標時點基本股數，另加合約現值每股）", "US$", "=ps_med*rel_adj*(C{ttmt}+cc_ps*F{ccr})/IF(cmp_sh=1,C{shv},F{shbend})+(1-cc_ps)*C{ccpv}*C{roll}/C{shv}"),
        ("tps", "情境目標價（DCF 與 Comparable 依權重）", "US$", "=w_dcf*C{tpdcf}+(1-w_dcf)*C{tpcmp}"),
        ("gate", "收支關卡：FY2027–FY2031 自由現金流（扣股利）合計", "US$M", "=SUM(F{fcf}:J{fcf})"),
    ]
    r = scal_start; ws.cell(r - 1, 1, "八、DCF 彙總與目標價").font = BOLD
    for k, lab, u, f in scal:
        sc_rows[k] = r; r += 1
    allrows = dict(rows); allrows.update(sc_rows); allrows.update(XR)
    pat = re.compile(r"\[([a-z0-9_A-Z]+?)(-1)?\]")
    LK = rows
    def conv(t, col, prevcol):
        def sub(m):
            k, prev = m.group(1), m.group(2)
            return f"{prevcol if prev else col}{LK[k]}"
        t = re.sub(r"\$E\[([A-Za-z0-9_]+)\]", lambda m: f"$E${LK[m.group(1)]}", t)
        t = re.sub(r"\$M\[([A-Za-z0-9_]+)\]", lambda m: f"$M${LK[m.group(1)]}", t)
        t = re.sub(r"\$N\[([A-Za-z0-9_]+)\]", lambda m: f"$N${LK[m.group(1)]}", t)
        return pat.sub(sub, t)
    ws["A3"] = "項目"; ws["B3"] = "單位"
    for y in YEARS: ws[f"{COLS[y]}3"] = f"FY{y}{'A' if y <= 2025 else 'E'}"
    ws["L3"] = "說明"; ws["M3"] = "FY2026 Q4E"; ws["N3"] = "FY2026 前九個月A"
    for c in "ABCDEFGHIJKLMN": ws[f"{c}3"].font = BOLD
    for s in spec:
        if s.get("hdr"):
            ws.cell(s["row"], 1, s["label"]).font = BOLD; continue
        r = s["row"]; ws.cell(r, 1, s["label"]); ws.cell(r, 2, s["unit"])
        if s["bold"]: ws.cell(r, 1).font = BOLD
        for i, y in enumerate(YEARS):
            col = COLS[y]; prevcol = CL(2 + i)
            if s["key"] == "yr": v = y
            elif y <= 2026:
                h = s["h"]; v = h[i] if h else None
                if isinstance(v, str): v = conv(v, col, prevcol)
            else:
                v = s["f"]; v = conv(v, col, prevcol) if v else None
            if v is None: continue
            c = ws[f"{col}{r}"]; c.value = v; c.number_format = s["fmt"]
        if s["m"]:
            c = ws[f"M{r}"]; c.value = conv(s["m"], "M", "L"); c.number_format = s["fmt"]
        if s["n"]:
            c = ws[f"N{r}"]; c.value = conv(s["n"], "N", "L"); c.number_format = s["fmt"]
        if s["note"]: ws.cell(r, 12, s["note"])
    for k, lab, u, f in scal:
        r = sc_rows[k]; ws.cell(r, 1, lab); ws.cell(r, 2, u)
        ff = f.format(**{kk: vv for kk, vv in allrows.items()})
        c = ws.cell(r, 3, ff); c.number_format = "#,##0.00" if u in ("US$", "x", "年") else ("0.0%" if u == "%" else "#,##0.0")
    ws.column_dimensions["A"].width = 78; ws.column_dimensions["B"].width = 9; ws.column_dimensions["L"].width = 56; ws.column_dimensions["M"].width = 12; ws.column_dimensions["N"].width = 14
    for y in YEARS: ws.column_dimensions[COLS[y]].width = 11
    # 延伸期區塊內容
    ws.cell(ext_hdr, 1, "七b、延伸期 FY2033–FY2037（G13b；ext_on＝1 時進 DCF；營收年增線性收斂到永續成長率、股票薪酬占營收向 sbc_term 收斂；欄 C..G＝FY2033E..FY2037E）").font = BOLD
    ws.cell(ext_hdr + 1, 1, "延伸期年度").font = BOLD
    for i in range(5):
        c = CL(3 + i); ws[f"{c}{ext_hdr + 1}"] = f"FY{2033 + i}E"; ws[f"{c}{ext_hdr + 1}"].font = BOLD
    for key, lab, u, fm in XSPEC:
        rr = XR[key]; ws.cell(rr, 1, lab); ws.cell(rr, 2, u)
        for i in range(5):
            c = CL(3 + i); pc = CL(2 + i) if i else "K"
            X = lambda k, col=c: f"{col}{XR[k]}"
            prev_rev = f"$K{rows['revc']}" if i == 0 else f"{pc}{XR['x_rev']}"
            f = {
                "x_k": i + 1,
                "x_g": f"=($K{rows['revc']}/$J{rows['revc']}-1)+(g-($K{rows['revc']}/$J{rows['revc']}-1))*{X('x_k')}/5",
                "x_rev": f"={prev_rev}*(1+{X('x_g')})",
                "x_s": f"=$K{rows['sbcp']}-sbc_conv*($K{rows['sbcp']}-sbc_term)*{X('x_k')}/5",
                "x_sbc": f"={X('x_s')}*{X('x_rev')}",
                "x_ebit": f"=(($K{rows['ngebit']}-$K{rows['ccn']}-$K{rows['sbcx']})/$K{rows['revc']}+(1-sbc_cash)*($K{rows['sbcp']}-{X('x_s')}))*{X('x_rev')}",
                "x_ebm": f"={X('x_ebit')}/{X('x_rev')}",
                "x_ngm": f"={X('x_ebm')}+{X('x_s')}+ptax",
                "x_tax": f"=$K{rows['taxc']}",
                "x_nopat": f"={X('x_ebit')}-MAX(0,{X('x_ebit')})*{X('x_tax')}",
                "x_da": f"=dep_pct*{X('x_rev')}",
                "x_cxr": f"=($K{rows['cxx']}-$K{rows['ccx']})/$K{rows['revc']}+ext_cx*($C{XR['x_c37']}-($K{rows['cxx']}-$K{rows['ccx']})/$K{rows['revc']})*{X('x_k')}/5",
                "x_c37": (f"=($K{rows['dax']}-$K{rows['amortx']}-$K{rows['ccd']})/$K{rows['revc']}+$G{XR['x_nwc']}/$G{XR['x_rev']}+(g/(wacc+ronic_x))*MAX(0,$G{XR['x_nopat']})/$G{XR['x_rev']}" if i == 0 else None),
                "x_fn": f"=IF({X('x_nopat')}>0,{X('x_fcff')}/{X('x_nopat')},\"N/M\")",
                "x_cx": f"={X('x_cxr')}*{X('x_rev')}",
                "x_nwc": f"=nwc_r*({X('x_rev')}-{prev_rev})",
                "x_fcff": f"={X('x_nopat')}+{X('x_da')}-{X('x_cx')}+{X('x_nwc')}",
                "x_t": f"=$K{rows['tt']}-0.25+{X('x_k')}",
                "x_df": f"=1/(1+wacc)^{X('x_t')}",
                "x_pv": f"={X('x_fcff')}*{X('x_df')}",
                "x_fcffs": f"={X('x_fcff')}+{X('x_sbc')}",
                "x_pvs": f"={X('x_fcffs')}*{X('x_df')}",
                "x_dsl": f"=IF({X('x_ebit')}>0,1-{X('x_tax')},1)",
            }[key]
            if f is None: continue
            cc = ws[f"{c}{rr}"]; cc.value = f; cc.number_format = fm
    rows.update(XR)
    # 標準損益表
    r = max(sc_rows.values()) + 2
    ws.cell(r, 1, "標準損益表（GAAP；US$M，EPS 為 US$）——由上方各列引用").font = BOLD; r += 1
    std = {}
    LK = dict(rows)
    ws.cell(r, 1, "標準損益表年度"); std["hdr"] = r
    for y in YEARS: ws[f"{COLS[y]}{r}"] = f"FY{y}{'A' if y <= 2025 else 'E'}"
    r += 1
    def srow(key, label, f_hist, f_fut=None, fmt="#,##0.0", unit="US$M"):
        nonlocal r
        ws.cell(r, 1, label); ws.cell(r, 2, unit); std[key] = r
        for i, y in enumerate(YEARS):
            col = COLS[y]; prevcol = CL(2 + i)
            t = f_hist if (y <= 2026 or f_fut is None) else f_fut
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
    ws.cell(r, 1, "營收年增率（比率區）"); ws.cell(r, 2, "%"); std["r_yoy"] = r
    ws.cell(r + 1, 1, "毛利率（比率區）"); ws.cell(r + 1, 2, "%"); std["r_gm"] = r + 1
    ws.cell(r + 2, 1, "營業利益率（比率區）"); ws.cell(r + 2, 2, "%"); std["r_om"] = r + 2
    ws.cell(r + 3, 1, "淨利率（比率區）"); ws.cell(r + 3, 2, "%"); std["r_nm"] = r + 3
    ws.cell(r + 4, 1, "淨利年增率"); ws.cell(r + 4, 2, "%"); std["r_niy"] = r + 4
    for i, y in enumerate(YEARS):
        col = COLS[y]; prevcol = CL(2 + i)
        ws[f"{col}{r}"] = f"={col}{std['yoy']}"; ws[f"{col}{r+1}"] = f"={col}{std['gm']}"; ws[f"{col}{r+2}"] = f"={col}{std['om']}"; ws[f"{col}{r+3}"] = f"={col}{std['nm']}"
        if i > 0: ws[f"{col}{r+4}"] = f'=IF({prevcol}{std["ni"]}>0,{col}{std["ni"]}/{prevcol}{std["ni"]}-1,"N/M")'
        for k in range(5): ws[f"{col}{r+k}"].number_format = "0.0%"
    r += 6
    ws.cell(r, 1, "標準損益表說明：GAAP 口徑（含股票薪酬、收購無形資產攤銷、重組費用）；公司與市場主要使用 non-GAAP（上方「五、損益鏈」與 Non-GAAP EPS 列）。FY2026E 營業成本＝前九個月實績＋Q4 預測依 TTM 營業成本占總成本比切分，預測期營業成本＝該比例 ×（營收 − GAAP EBIT），營業費用為其餘（Assumed 切分，不影響營業利益）。").alignment = Alignment(wrap_text=False)
    std["note"] = r
    for i, y in enumerate(YEARS):
        col = COLS[y]
        if y <= 2025:
            ws[f"{col}{std['cogs']}"] = f"=h_cogs_{_yy(y)}"; ws[f"{col}{std['opex']}"] = f"=h_opex_{_yy(y)}"
        elif y == 2026:
            ws[f"{col}{std['cogs']}"] = f"=h_9m26_cogs+cogs_sh*(M{rows['rev']}-M{rows['ebitg']})"; ws[f"{col}{std['opex']}"] = f"=({col}{rows['rev']}-{col}{rows['ebitg']})-{col}{std['cogs']}"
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
            ws[f"{col}{rows['infsh2']}"] = f"=({col}{rows['dinfP']}*TK!$C$19/TK!$C$18+{col}{rows['dinfU']}*TK!$C$21/TK!$C$20)/{col}{std['cogs']}"
    allrows.update({"std_" + k: v for k, v in std.items()})
    rows.update({k: v for k, v in sc_rows.items()}); rows.update({"std_" + k: v for k, v in std.items()})
    return rows


def tier_f(u):
    return f'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'


# ====================================================================== 估值頁
PEER_DATE = dict(PEER_DATE0)
_pd = sorted(PEER_DATE[t] for _, t, _ in PEERS)
PEER_MIN, PEER_MAX = _pd[0], _pd[-1]
PEER_N_ON = sum(1 for d in _pd if d == PXC["date"])
PEERTXT = f"價格日 {PEER_MIN}，全為現價日" if (PEER_MIN == PEER_MAX == PXC["date"]) else f"價格日 {PEER_MIN} 至 {PEER_MAX}，{PEER_N_ON} 家為現價日"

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
    put("beta", "β（Blume 調整後中位數）", "=beta", fmt="0.000")
    put("erp", "股權風險溢酬", "=erp", fmt="0.00%")
    put("ke", "股權成本 ke＝rf＋β×ERP", "=B{rf}+B{beta}*B{erp}", fmt="0.00%")
    put("kdat", "稅後債務成本（rf ＋ 利差）× (1 − 終端現金稅率)", "=(rf+kd_sp)*(1-tax_T)", fmt="0.00%")
    put("ew", "股權市值（現價 × 評價日股數）", "=px*(sh_out+rsu)", fmt="#,##0")
    put("dw", "債務（可轉債本金）", "=debt_p", fmt="#,##0")
    put("wacc", "WACC（含 Sens 加減）", "=B{ew}/(B{ew}+B{dw})*B{ke}+B{dw}/(B{ew}+B{dw})*B{kdat}+wacc_adj", fmt="0.00%", bold=True)
    put("gg", "永續成長率 g", "=g", fmt="0.00%")
    put("ronic", "RONIC（預設＝WACC）", "=B{wacc}+ronic_x", fmt="0.00%")
    put("sec2", "目標價與評等（目標時點＝現價日起 12 個月）", bold=True)
    put("px", f"現價（{PXC['date']} 收盤）", "=px", fmt="#,##0.00")
    put("tp", "加權目標價（DCF 與 Comparable 加權）", "=w_dcf*B{tpdcf}+(1-w_dcf)*B{tpcmp}", bold=True)
    put("tpdcf", "DCF 目標價（三情境加權）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpdcf"],) * 3))
    put("tpcmp", "Comparable 目標價（同業 P/S 法，三情境加權）", "=tp_wA*PL_A!C%d+tp_wB*PL!C%d+tp_wC*PL_C!C%d" % ((R["tpcmp"],) * 3))
    put("cons", "市場共識目標價（賣方 30 家平均，2026-11-09）", "=cons_tp", note="顯示用，只作對照，不進模型")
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
    for k, lab, u in [("pvx", "明確期 FCFF 現值", "#,##0"), ("pvext", "延伸期 FCFF 現值（FY2033–FY2037；In 頁 ext_on＝0 時為 0）", "#,##0"), ("pvtv", "永續價值現值（ext_on＝1：FY2037 年底；＝0：FY2032 年底）", "#,##0"), ("ev", "企業價值 EV", "#,##0"), ("ncash", "淨現金", "#,##0"), ("eqv", "股權價值", "#,##0"),
                      ("shv", "評價日股數（百萬）", "#,##0.0"), ("vps", "每股價值（評價日；原始讀數，未加下限）", "#,##0.00"), ("evf", "加權用企業價值 EV（下限 0＝MAX(0, EV)；G9 第 1 條，預設、可撤回：In 頁 ev_floor 改 0；原始讀數見上方 EV 列）", "#,##0"), ("vpsf", "加權用每股價值（評價日；以加權用 EV 計；進 DCF 目標價）", "#,##0.00"), ("tpdcf", "DCF 目標價", "#,##0.00"), ("tvsh", "永續價值占 EV", "0.0%")]:
        put("d_" + k, lab, "=PL_A!C%d" % R[k], "=PL!C%d" % R[k], "=PL_C!C%d" % R[k], fmt=u)
    put("sec4", "同業 P/S（Comparable 主腿；與歷史相對倍數同口徑；6 家，另列 Zscaler 對照，價格日各異，見逐家列）", bold=True)
    for k, tk, nm in PEERS:
        put("ps_" + k, ("對照（不計入中位）：" if k == "zs" else "") + f"同業 P/S：{nm}（{tk}；價格日 {PEER_DATE.get(tk, '未取得')}）", "=ps_" + k, fmt="0.00")
    put("psmed", "同業中位 P/S（6 家；不做迴歸）", "=MEDIAN(B{ps_crwd}:B{ps_s})", fmt="0.00", bold=True)
    put("adj", "歷史相對倍數（PS 與 PSG 兩讀數幾何平均）", "=rel_adj", fmt="0.00", note="rel_target.py 重算（RelHist 頁；Derived）；主腿用 P/S 是為與 PS／PSG 相對值同口徑，避免重複計入利潤率差")
    put("ttm", "目標時點 TTM 營收（A／B／C；US$M）", "=PL_A!C%d" % R["ttmt"], "=PL!C%d" % R["ttmt"], "=PL_C!C%d" % R["ttmt"], fmt="#,##0")
    put("cmp", "Comparable 目標價（A／B／C）", "=PL_A!C%d" % R["tpcmp"], "=PL!C%d" % R["tpcmp"], "=PL_C!C%d" % R["tpcmp"])
    put("sec4b", "對照：現價 P/S（不進加權目標價）", bold=True)
    put("psn", f"Cloudflare 自身 P/S（{PXC['date']}；市值÷TTM 營收）", "=ps_net", fmt="0.00")
    put("psnr", "Cloudflare 自身 P/S ÷ 同業中位 P/S（本公司現行相對值）", "=B{psn}/B{psmed}", fmt="0.00", note="與 RelHist 歷史相對倍數（PS 讀數）可直接比較")
    put("psmod", "現價 ÷ 模型 FY2027 營收每股（情境 B；以評價日股數）", "=px/(PL!F%d/PL!C%d)" % (R["rev"], R["shv"]), fmt="0.00", note="現價隱含的 P/S（FY2027E 營收基礎）")
    put("sec5", "期間與評等邊界", bold=True)
    put("per_d", "折現期間（評價日 → 目標時點，年）", "=(tp_date-val_date)/365", fmt="0.00")
    put("per_h", "持有期間（現價日 → 目標時點，年）", "=(tp_date-px_date)/365", fmt="0.00")
    put("bdist", "加權上檔空間距最近評等邊界（百分點）", "=MIN(ABS(B{up}-0.5),ABS(B{up}-0.25),ABS(B{up}+0.25),ABS(B{up}+0.5))*100", fmt="0.0")
    put("bflag", "距邊界揭露（不到 5 個百分點才顯示）", '=IF(B{bdist}<5,"加權上檔空間距最近評等邊界只差 "&TEXT(B{bdist},"0.0")&" 個百分點","距最近評等邊界 "&TEXT(B{bdist},"0.0")&" 個百分點（未貼近）")')
    put("attr_d", "上檔空間歸因：DCF 貢獻（w × (DCF − 現價) ÷ 現價）", "=w_dcf*(B{tpdcf}-B{px})/B{px}", fmt="+0.0%;-0.0%", note="本三列是加權上檔空間（對現價）的歸因，不是 DCF 與 Comparable 兩法落差的分解；後者見下方『DCF 與 Comparable 落差分解』")
    put("attr_c1", "上檔空間歸因：Comparable 同業中位倍數貢獻（(1 − w) × (Comparable ÷ 調整係數 − 現價) ÷ 現價）", "=(1-w_dcf)*(B{tpcmp}/rel_adj-B{px})/B{px}", fmt="+0.0%;-0.0%")
    put("attr_c2", "上檔空間歸因：歷史相對倍數調整貢獻（(1 − w) × (Comparable − Comparable ÷ 調整係數) ÷ 現價）", "=(1-w_dcf)*(B{tpcmp}-B{tpcmp}/rel_adj)/B{px}", fmt="+0.0%;-0.0%", note="三段相加＝加權上檔空間")
    put("sec6", "DCF 與 Comparable 落差分解（三情境加權目標價口徑，美元／股；G12 第 3 條；全部公式）", bold=True)
    put("gap_t", "總落差：Comparable 目標價 − DCF 目標價", "=B{tpcmp}-B{tpdcf}", note="下列四項相加＝總落差（核對列＝0）；從標準 DCF 走到 Comparable：DCF ＋ 股票薪酬項 ＋ 淨現金項 ＋ 相對倍數重估 ＋ 殘差 ＝ Comparable")
    put("gap_sbc", "股票薪酬項＝DCF（股票薪酬加回）目標價 − DCF（標準）目標價", "=B{tpsb}-B{tpdcf}", note="P/S 主腿是股權口徑、不扣股票薪酬；標準 DCF 把股票薪酬當費用。加回版仍為 DCF（含淨現金），只作對照")
    nc = "+".join("%s*%s!C%d/%s!C%d*%s!C%d" % (w, sh, R["ncash"], sh, R["shv"], sh, R["roll"]) for w, sh in (("tp_wA", "PL_A"), ("tp_wB", "PL"), ("tp_wC", "PL_C")))
    put("gap_nc", "淨現金項＝−（淨現金 ÷ 評價日股數 × 折現推進倍數；三情境加權）", "=-(" + nc + ")", note="DCF 股權價值含淨現金（現金與證券 − 可轉債本金）；P/S 主腿（市值÷營收）是股權口徑、不另加淨現金，所以這一項把 DCF 的淨現金扣掉再比")
    put("gap_rr", "相對倍數重估：Comparable 的相對倍數由現行 %.2f 回到歷史 %.2f 所減少的金額（−Comparable × (現行 ÷ 歷史 − 1)）" % (PSJ["companies"]["cloudflare"]["own_ps"] / PSG["peer_median_ps"], RELG["geo_base"]), "=-B{tpcmp}*(B{psnr}/rel_adj-1)", note="現行＝本公司現價 P/S ÷ 同業中位 P/S（Val 對照列）；歷史＝共用庫 PS 與 PSG 兩讀數幾何平均。標題中的兩個倍數為建置時讀數，下方金額為活公式")
    put("gap_res", "殘差：同業倍數（以現行相對倍數）隱含的營運價值 − DCF（股票薪酬加回、不含淨現金）營運價值", "=B{gap_t}-B{gap_sbc}-B{gap_nc}-B{gap_rr}", note="＝成長、利益率、折現率與終值假設的分歧加上情境加權的非線性；不是已解釋的項目，是剩下的差")
    put("gap_chk", "核對：四項合計 − 總落差（應為 0）", "=B{gap_sbc}+B{gap_nc}+B{gap_rr}+B{gap_res}-B{gap_t}", fmt="0.000")
    for r in range(3, put.r):
        for col in (2, 3, 4):
            c = ws.cell(r, col)
            if isinstance(c.value, str) and "{" in c.value:
                c.value = re.sub(r"\{(\w+)\}", lambda m: str(rows[m.group(1)]), c.value)
    for k in ("ke", "wacc"): bname(wb, k, f"Val!$B${rows[k]}")
    bname(wb, "ps_med", f"Val!$B${rows['psmed']}")
    bname(wb, "ps_rel_live", f"Val!$B${rows['psnr']}")
    ws.column_dimensions["A"].width = 78; ws.column_dimensions["E"].width = 70
    for c in "BCD": ws.column_dimensions[c].width = 14
    return rows


# ====================================================================== RelHist
def relhist(wb, ws):
    g = RELG
    ws["A1"] = "RelHist — 歷史相對倍數（共用歷史庫，六家同業重算）：本公司 ÷ 同業中位數的 PS 與 PSG 相對值；基準＝兩讀數幾何平均（Derived）"
    ws["A2"] = "來源：software_ai/data/tools/rel_target.py 讀共用歷史庫（software_ai/data/relmult_hist/*.csv），Zscaler 移出；同業 " + "、".join(g["peers"]) + "；資料為共用庫自 StockAnalysis 季度比率頁取得。本頁數值為庫內讀值的逐點複製，改版時重讀 JSON。"
    ws["A3"] = RELJ["method"] + "。" + RELJ["align"] + "。" + RELJ["ttm_growth_method"]
    ws["A4"] = "套用：Comparable 主腿為同業 P/S × 本頁相對倍數 × 目標時點 TTM 核心營收 ÷ 目標時點基本股數，與 PS／PSG 相對值同口徑（相對值已內含利潤率差）。"
    for j, h in enumerate(["財季末（對齊日曆季末）", "實際財季末", "NET 市銷率", "同業中位市銷率", "同業家數", "PS 相對值", "PSG 相對值"]):
        ws.cell(6, 1 + j, h).font = BOLD
    r0 = 7
    for i, (a, b) in enumerate(zip(g["ps_series"], g["psg_series"])):
        r = r0 + i
        ws.cell(r, 1, a["q"]); ws.cell(r, 2, a["actual"])
        for col, v in ((3, a["company"]), (4, a["peer_median"]), (5, a["n_peers"]), (6, a["rel"]), (7, b["rel"])):
            if v is not None:
                c = ws.cell(r, col, v); c.font = BLUE; c.number_format = "0.00"
    r = r0 + len(g["ps_series"]) + 1
    items = [("PS 讀數（歷史中位）", g["ps_reading"], "rel_ps"), ("PSG 讀數（歷史中位 × 目標日成長比）", g["psg_reading"], "rel_psg"),
             ("相對倍數基準 geo_base（兩讀數幾何平均）", g["geo_base"], "rel_med"), ("Sens 低（sens.low）", g["sens"]["low"], "rel_lo"), ("Sens 高（sens.high）", g["sens"]["high"], "rel_hi"),
             ("PS 單獨（ps_only）", g["sens"]["ps_only"], None), ("PSG 單獨（psg_only）", g["sens"]["psg_only"], None),
             ("PS 歷史最低／最高", g["sens"]["ps_low"], None), ("", g["sens"]["ps_high"], None), ("PSG 歷史最低／最高", g["sens"]["psg_low"], None), ("", g["sens"]["psg_high"], None),
             ("兩讀數差異（|PSG ÷ PS − 1|）", g["divergence"], None), ("差異是否超過 30%（1＝是）", 1 if g["divergence_gt_30pct"] else 0, "rel_div"),
             ("成長比（本公司核心營收 ÷ 同業中位；兩邊都是目標日往前四季；" + "、".join(g["growth_ratio"]["proxy"]) + " 取不到前瞻值，用過去四季代替）", g["growth_ratio"]["value"], "rel_gr"), ("本公司核心營收年增（目標日往前四季）", g["growth_ratio"]["company_g"], None), ("同業中位營收年增（目標日往前四季）", g["growth_ratio"]["peer_median_g"], None),
             ("有效點數 PS", g["valid_points"]["ps"], None), ("有效點數 PSG", g["valid_points"]["psg"], None)]
    for lab, v, nm in items:
        ws.cell(r, 1, lab); c = ws.cell(r, 2, v); c.font = BLUE; c.number_format = "0.00"
        if nm: bname(wb, nm, f"RelHist!$B${r}")
        r += 1
    ws.cell(r, 1, "base_source"); ws.cell(r, 2, g["base_source"]); r += 1
    ws.cell(r, 1, "本公司現行 P/S 相對值（現價 P/S ÷ 同業中位，Val 頁；對照，不進基準）"); c = ws.cell(r, 2, "=ps_rel_live"); c.number_format = "0.00"
    ws.column_dimensions["A"].width = 70
    for c in "BCDEFG": ws.column_dimensions[c].width = 18


# ====================================================================== RevDCF
def revdcf(wb, ws, R, V):
    ws["A1"] = "RevDCF — 反向 DCF：現價隱含什麼（情境 B；DCF 單法；一階線性近似：EV 對核心 Non-GAAP 營業利益率起點近似線性，損失年度無稅盾已由斜率列處理）"
    ws["A2"] = "只解一個變數：核心 Non-GAAP 營業利益率起點（其後每年改善路徑不動，含延伸期與終值；延伸期 EBIT 利益率鎖在 FY2032 的 Non-GAAP 水準，所以延伸期各年同樣吃到核心率變動，終值接在 FY2037 年底；In 頁 ext_on＝0 時回到終值接 FY2032 年底的算法）；其餘輸入不動。反解值是「DCF 目標價＝現價」的點，不是評等門檻；加權目標價另含同業 P/S，不在此解。解值為一階近似，已另以整本重算驗證：v0.3 建置時將核心率起點加 1 個百分點整本重算，情境 B 企業價值增加 742.8 百萬美元，解析式（下方三列加總，延伸期列已扣 c37 隨 NOPAT37 增加的資本支出回饋）為 748.5，差 0.8%（損失年度與獲利年度交界的稅盾符號造成）；In 頁 ext_on＝0 時同法整本重算 633.1 對解析式 638.8，差 0.9%。"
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
    put("d1", "每 1 個百分點核心率對 EV 的影響（明確期）", "=0.01*SUMPRODUCT((PL!F%d:K%d+PL!F%d:K%d-PL!F%d:K%d),PL!F%d:K%d,PL!F%d:K%d)" % (R["revc"], R["revc"], R["eros"], R["eros"], R["rsl"], R["rsl"], R["dslope"], R["dslope"], R["dfm"], R["dfm"]), "#,##0")
    put("d1x", "每 1 個百分點核心率對 EV 的影響（延伸期 FY2033–FY2037，已扣資本支出回饋；ext_on＝0 時為 0）", "=IF(ext_on=1,0.01*(PL!K%d+PL!K%d-PL!K%d)/PL!K%d*(SUMPRODUCT(PL!C%d:G%d,PL!C%d:G%d,PL!C%d:G%d)-ext_cx*(g/(wacc+ronic_x))*IF(PL!G%d>0,1,0)*PL!G%d*SUMPRODUCT(PL!C%d:G%d,PL!C%d:G%d,PL!C%d:G%d)/5),0)" % (R["revc"], R["eros"], R["rsl"], R["revc"], R["x_rev"], R["x_rev"], R["x_dsl"], R["x_dsl"], R["x_df"], R["x_df"], R["x_nopat"], R["x_dsl"], R["x_k"], R["x_k"], R["x_rev"], R["x_rev"], R["x_df"], R["x_df"]), "#,##0", "延伸期 EBIT ＝ 利益率 × 營收，利益率鎖在 FY2032 Non-GAAP 水準，所以核心率變動乘上 FY2032 的（營收＋侵蝕−轉售）÷ 營收，再乘各年營收；c37 含 (g÷RONIC)×NOPAT37，核心率提高使 NOPAT37 變高、延伸期資本支出（隨 k÷5 線性走向 c37）跟著增加，本列已扣這項回饋（ext_cx＝1 時）")
    put("d2", "每 1 個百分點核心率對 EV 的影響（終值；ext_on＝1 時終值年為 FY2037）", "=IF(tv_alt=1,0,0.01*(PL!K%d+PL!K%d-PL!K%d)/PL!K%d*IF(ext_on=1,PL!G%d,PL!K%d)*(1+g)*(1-PL!K%d)*(1-g/%s)/(wacc-g)/(1+wacc)^%s)" % (R["revc"], R["eros"], R["rsl"], R["revc"], R["x_rev"], R["revc"], R["taxc"], P("ronic"), P("tvt")), "#,##0")
    put("pvext", "延伸期 FCFF 現值（情境 B；US$M；ext_on＝0 時為 0）", "=" + P("pvext"), "#,##0")
    put("m0", "模型核心 Non-GAAP 營業利益率起點（FY2026 下半年）", "=nm_st+nm_adj", "0.0%")
    put("m1", "現價隱含核心 Non-GAAP 營業利益率起點（改善路徑不動）", "=B{m0}+(B{evt}-B{evb})/(B{d1}+B{d1x}+B{d2})*0.01", "0.0%")
    put("pvx", "明確期 FCFF 現值（情境 B；US$M）", "=" + P("pvx"), "#,##0")
    put("tvn", "現價所需終值（ext_on＝1：FY2037 年底；＝0：FY2032 年底；US$M）", "=(B{evt}-B{pvx}-B{pvext})*(1+wacc)^" + P("tvt"), "#,##0")
    put("tvm", "模型終值（同上年底，US$M）", "=" + P("tv"), "#,##0")
    put("qq", "所需終值 × (WACC − g) ÷ 終端年 NOPAT（＜1 才有 RONIC 解）", "=B{tvn}*(wacc-g)/" + P("nopat33"), "0.00")
    put("rq", "現價所需 RONIC（其餘不動；模型取 WACC；終端年 NOPAT 為負時無解）", '=IF(AND(B{qq}<1,%s>0),g/(1-B{qq}),"無解")' % P("nopat33"), "0.0%")
    put("m1x", "隱含 Non-GAAP 營業利益率 − 模型", "=B{m1}-B{m0}", "+0.0%;-0.0%")
    put("evs", "現價隱含 EV ÷ FY2027E 營收（情境 B）", "=B{evt}/PL!F%d" % R["rev"], "0.0")
    put("evs2", "模型 EV ÷ FY2027E 營收", "=B{evb}/PL!F%d" % R["rev"], "0.0")
    put("tvsh", "模型永續價值占 EV", "=" + P("tvsh"), "0.0%")
    put("sbc", "對照：FY2032 股票薪酬占營收（模型；現金流量表口徑，不含雇主稅）", "=PL!K%d/PL!K%d" % (R["sbcc2"], R["revc"]), "0.0%")
    put("note", "解讀", '=IF(B{m1}>1,"無解：核心 Non-GAAP 營業利益率須達 "&TEXT(B{m1},"0%")&"，超過 100%（營收全部變成利益也不夠）。RONIC＝WACC 時永續成長不增加價值（終值＝NOPAT×(1＋g)÷WACC），"&IF(ISNUMBER(B{rq}),"須 RONIC 達 "&TEXT(B{rq},"0.0%")&"（模型 "&TEXT(wacc,"0.0%")&"）或明確期營收與利益遠高於模型。",IF(PL!C'+str(R["nopat33"])+'<=0,"終端年 NOPAT 為負，RONIC 無解，須明確期營收與利益遠高於模型。","任何 RONIC 都不夠，須明確期營收與利益遠高於模型。")),"現價隱含核心 Non-GAAP 營業利益率起點 "&TEXT(B{m1},"0.0%")&"，"&IF(B{m1}>B{m0},"高於","低於")&"模型的 "&TEXT(B{m0},"0.0%")&"（差 "&TEXT(ABS(B{m1x})*100,"0.0")&" 個百分點，改善路徑不動）；終值只給 RONIC＝WACC。")')
    for r in range(4, put.r):
        c = ws.cell(r, 2)
        if isinstance(c.value, str) and "{" in c.value: c.value = re.sub(r"\{(\w+)\}", lambda m: str(rows[m.group(1)]), c.value)
    ws.column_dimensions["A"].width = 70; ws.column_dimensions["B"].width = 16
    return rows


# ====================================================================== Recon
def recon(wb, ws, R, V):
    ws["A1"] = "Recon — 對帳：模型（情境 B）與公司指引、市場共識、實績的口徑對照；方向字樣由公式依數值組字"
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
    P = lambda k, col="F": f"PL!{col}{R[k]}"
    head("1. 合併層：FY2026 與 FY2027 模型（情境 B）對公司指引與共識（指引只作對照，不進基準）", ["項目", "模型（情境 B）", "指引低", "指引高", "共識", "判定（模型對指引）", "說明"])
    row("q4rev", ["FY2026 Q4 營收（US$M）", "=" + P("rev", "M"), "=g_rev_q4_lo", "=g_rev_q4_hi", None, rng("B{r}", "C{r}", "D{r}"), "指引 2026-12-14 上調（原 845–846）；模型 Q4 取指引中點（季末前兩週的更新）；最近兩季實績比指引上緣高 4.7%、6.2%（見 1b2）"], [None, N0, N0, N0])
    row("q4ng", ["FY2026 Q4 Non-GAAP 營業利益（US$M）", "=" + P("ngebit", "M"), "=g_ng_q4_lo", "=g_ng_q4_hi", None, rng("B{r}", "C{r}", "D{r}"), "模型 Q4 取指引中點"], [None, N0, N0, N0])
    row("fyrev", ["FY2026 全年營收（US$M）", "=" + P("rev", "E"), "=g_rev_lo", "=g_rev_hi", None, rng("B{r}", "C{r}", "D{r}"), "九個月實績＋Q4 預測"], [None, N0, N0, N0])
    row("fyng", ["FY2026 全年 Non-GAAP 營業利益（US$M）", "=" + P("ngebit", "E"), "=g_ng_lo", "=g_ng_hi", None, rng("B{r}", "C{r}", "D{r}"), ""], [None, N0, N0, N0])
    row("fyeps", ["FY2026 全年 Non-GAAP EPS（US$）", "=" + P("ngeps", "E"), "=g_eps_lo", "=g_eps_hi", None, rng("B{r}", "C{r}", "D{r}", "0.0"), "指引為單點；模型股數另依 Q3 水準推算"], [None, "0.00", "0.00", "0.00"])
    row("rev", ["FY2027 營收（US$M；含合約）", "=" + P("rev"), None, None, "=cons_rev27", '="模型 "&TEXT(B{r}/E{r}-1,"+0.0%;-0.0%")&" 對共識（共識 30 家，2026-11-09，合約公布前）；核心營收 "&TEXT(PL!F' + str(R["revc"]) + '/E{r}-1,"+0.0%;-0.0%")', "FY2027 無公司指引（未找到）；共識為 Interested-party，只作對照"], [None, N0, None, None, N0])
    row("nm", ["FY2027 Non-GAAP 營業利益率", "=" + P("ngm"), None, None, None, "共識未找到", "FY2027 指引與共識利益率均未找到"], [None, "0.0%"])
    row("eps", ["FY2027 GAAP EPS（US$；共識口徑未明）", "=" + P("epsx"), None, None, "=cons_eps27", '="模型 "&TEXT(B{r},"0.00")&" 對共識 "&TEXT(E{r},"0.000")&"：口徑（GAAP 或 non-GAAP）未明，不作判定"', "Simply Wall St 轉載"], [None, "0.000", None, None, "0.000"])
    row("t28", ["FY2028 全年核心營收（US$M；不含 CPU 運算合約，與目標提出時口徑一致）對管理層「2028 年底前年化營收 5,000」", "=" + P("revc", "G"), "=t_rev28", "=t_rev28", None, '="全年營收與年化營收口徑不同：模型 FY2028 全年核心營收為目標年化值的 "&TEXT(B{r}/C{r},"0%")', "管理層目標 Interested-party；不校準"], [None, N0, N0, N0])
    row("tom", ["FY2032 Non-GAAP 營業利益率（含 AI 淨效果）對管理層長期營業利益率 30%", "=" + P("ngm", "K"), "=t_om", "=t_om", None, '="模型 FY2032 為 "&TEXT(B{r},"0.0%")&"，低於管理層長期模型 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點（口徑未標，推定 non-GAAP）"', "管理層目標 Interested-party；不校準"], [None, "0.0%", "0.0%", "0.0%"])
    r += 1
    head("1b. 指引沿革：FY2026 全年營收指引（Interested-party，只作參照）", ["財報日", "指引低", "指引高", "中點", "較上一版中點變動", "新指引對模型 FY2026E", "說明"])
    for key, d, lo, hi in (("o0", "2026-02-10（Q4 2025 財報）", "g0_rev_fy_lo", "g0_rev_fy_hi"), ("o1", "2026-05-07（Q1 2026 財報）", "g1_rev_fy_lo", "g1_rev_fy_hi"),
                           ("o2", "2026-08-06（Q2 2026 財報）", "g2_rev_fy_lo", "g2_rev_fy_hi"), ("o3", "2026-11-05（Q3 2026 財報）", "g3_rev_fy_lo", "g3_rev_fy_hi"), ("o4", "2026-12-14（合約公告）", "g_rev_lo", "g_rev_hi")):
        row(key, [d, "=" + lo, "=" + hi, "=(B{r}+C{r})/2", None if key == "o0" else "=D{r}-D{rm1}", '="模型 FY2026E 為指引中點的 "&TEXT(PL!E%d/D{r},"0.0%%")' % R["rev"] if key == "o4" else None, "每次都上調；模型第四季取 12 月 14 日指引中點" if key == "o4" else ""], [None, N0, N0, N0, N0])
    r += 1
    head("1b2. 季實績對上一季財報給出的指引（Interested-party 指引對 Verified 實績）", ["項目", "指引低", "指引高", "實績", "實績 ÷ 指引高 − 1", None, "說明"])
    row("q_q2", ["Q2 2026 營收（US$M）", "=g1_rev_q2_lo", "=g1_rev_q2_hi", "=Q!D4", "=D{r}/C{r}-1", None, "實績高於指引上緣"], [None, N0, N0, N0, "+0.0%;-0.0%"])
    row("q_q3", ["Q3 2026 營收（US$M）", "=g2_rev_q3_lo", "=g2_rev_q3_hi", "=Q!E4", "=D{r}/C{r}-1", None, "實績高於指引上緣"], [None, N0, N0, N0, "+0.0%;-0.0%"])
    r += 1
    head("1c. 2026 前九個月與 Q3 實績和模型 FY2026E 的關係（量測；不改值，不向指引收斂）", ["項目", "九個月實績", "TTM（至 2026-09-30）", "模型 FY2026E（情境 B）", "參照", "判讀（公式組字）", "說明"])
    row("c_rev", ["營收（US$M）", "=h_9m26_rev", "=h_ttm_rev", "=" + P("rev", "E"), '="FY2026 指引 "&TEXT(g_rev_lo,"#,##0")&"–"&TEXT(g_rev_hi,"#,##0")', '="九個月占模型 FY2026E 營收 "&TEXT(B{r}/D{r},"0.0%%")&"；模型 Q4 "&TEXT(PL!M%d,"#,##0")&"，較 Q4 2025 年增 "&TEXT(q4_g,"0%%")&"（Q3 年增 39%%）"' % R["rev"], ""], [None, N0, N0, N0])
    row("c_nm", ["Non-GAAP 營業利益率", "=h_9m26_ngebit/h_9m26_rev", "=h_ttm_ngebit/h_ttm_rev", "=" + P("ngm", "E"), '="Q3 "&TEXT(h_q326_ngebit/h_q326_rev,"0.0%")', '="九個月 "&TEXT(B{r},"0.0%")&"、Q3 "&TEXT(h_q326_ngebit/h_q326_rev,"0.0%")&"，模型 Q4 取 12 月 14 日指引 "&TEXT(nm_q4,"0.0%")&"，預測期起點取下半年平均 19.5%；FY2026E "&TEXT(D{r},"0.0%")', "營業利益率逐季上升；起點為重組後兩季（Q3 實績與 Q4 指引）的平均；季節性與重組效果分不出來"], [None, "0.0%", "0.0%", "0.0%"])
    row("c_sbc", ["股票薪酬＋雇主薪資稅（調節項口徑，含雇主稅）÷ 營收", "=h_9m26_sbc/h_9m26_rev", "=h_ttm_sbc/h_ttm_rev", "=" + P("sbcx", "E") + "/" + P("rev", "E"), "Sens 區間（含雇主稅）約 18%–24%（In 頁 sbc_pct 加 ptax）", '="九個月 "&TEXT(B{r},"0.0%")&"、TTM "&TEXT(C{r},"0.0%")&"，模型 FY2027 起以 TTM 為起點每年降 "&TEXT(sbc_dn*100,"0.0")&" 個百分點"', ""], [None, "0.0%", "0.0%", "0.0%"])
    row("c_cx", ["資本支出（購置＋資本化軟體）÷ 營收", "=(h_9m26_cx+h_9m26_capsw)/h_9m26_rev", "=(h_ttm_cx+h_ttm_capsw)/h_ttm_rev", "=" + P("cxx", "E") + "/" + P("rev", "E"), '="公司指引 "&TEXT(g_cx_lo,"0%")&"–"&TEXT(g_cx_hi,"0%")&"（網路資本支出）"', '="九個月 "&TEXT(B{r},"0.0%")&"；模型預測期取 FY2022–FY2025 平均 "&TEXT(cx_pct,"0.0%")&"，Sens 高案 18%"', "2026-10 新簽運算與機房承諾 461.1（3–10 年，未折現）支持較高資本支出"], [None, "0.0%", "0.0%", "0.0%"])
    row("c_fcf", ["自由現金流（公司定義；US$M）", "=h_9m26_fcf", "=h_ttm_fcf", "=" + P("fcf", "E"), None, '="九個月 FCF 率 "&TEXT(B{r}/h_9m26_rev,"0.0%%")&"，模型 FY2026E "&TEXT(D{r}/%s,"0.0%%")' % P("rev", "E"), ""], [None, N0, N0, N0])
    row("c_nc", ["淨現金（現金與可供出售證券 − 可轉債本金；US$M）", "=cash_0-debt_p", None, "=" + P("cash", "E") + "-debt_p", "評價日 2026-09-30", '="2026-09-30 淨現金 "&TEXT(B{r},"#,##0")&"（每股約 "&TEXT(B{r}/(sh_out+rsu),"0.0")&" 美元）；可轉債以本金計，2030 年票換股價約 247.67 低於現價，未計稀釋（capped call 上限 469.73 抵銷）"', ""], [None, N0, None, N0])
    row("c_sh", ["稀釋股數（百萬；non-GAAP）", "=h_9m26_ngsh", "=h_q326_ngsh", "=" + P("shavg", "E"), '="指引 "&TEXT(g_sh,"0")', "Q3 稀釋加權股數為預測起點", "只影響 EPS 對照列，不影響目標價（每股價值用評價日股數）"], [None, "#,##0.0", "#,##0.0", "#,##0.0"])
    r += 1
    head("2. 逐分部（單一應報導分部；官方只有合併營收，地區別營收為唯一官方拆分）", ["項目", "模型／公式", "公司揭露／加總", "差額", None, "指引／共識", "說明"])
    row("s1", ["FY2026E 防護範圍訂閱型營收（模型子列）", "=" + P("revP", "E"), None, None, None, "未找到：公司不拆分訂閱與用量營收", "Assumed 比例（用量占比 8%–30%）；分不出來"], [None, N0])
    row("s2", ["FY2026E 用量型營收（模型子列）", "=" + P("revU", "E"), None, None, None, "未找到", "同上"], [None, N0])
    row("t", ["FY2026E 合併營收（子列加總 vs 實績＋Q4 預測）", "=B{s1}+B{s2}".replace("{s1}", str(r - 2)).replace("{s2}", str(r - 1)), "=h_9m26_rev+" + P("rev", "M"), "=B{r}-C{r}", None, "指引見第 1 節", "應為 0"], [None, N0, N0, "0.0"])
    row("g25", ["FY2025 地區別營收：美國／EMEA／APAC／其他加總 − 合併營收", "=h_chk_geo_25", "=h_rev_25", None, None, "官方拆分", "四捨五入差 0.1"], [None, "0.0", N0])
    row("g26", ["2026 前九個月地區別營收：美國 1,078.189／EMEA 564.952／APAC 309.747／其他 165.441 加總 − 合併營收", "=1078.189+564.952+309.747+165.441-h_9m26_rev", "=(1078.189)/h_9m26_rev", "=564.952/h_9m26_rev", None, None, "美國占 C、EMEA 占 D（約）；10-Q 地區別營收；應為 0"], [None, "0.000", "0.0%", "0.0%"])
    row("q", ["2026 年 Q1＋Q2＋Q3 營收 − 前九個月營收", "=Q!H4", None, None, None, "Q 頁", "應為 0"], [None, "0.0"])
    r += 1
    head("3. 一次性項目與調節（Derived）", ["項目", "值", None, None, None, "說明", "出處"])
    row("rs", ["重組費用：已認列（九個月）／模型 Q4／計畫上限 165", "=h_9m26_restr", "=rs_q4", "=B{r}+C{r}", None, "合計與上限 165 的差見右欄", "10-Q；2026-05-07 公告約 20% 人力（>1,100 人）；現金 125、股票薪酬 35、其他 5"], [None, "0.0", "0.0", "0.0"])
    row("bridge", ["九個月 GAAP 營業損益調節差（非 GAAP − 股票薪酬 − 攤銷 − 其他 − 重組 − GAAP）", "=h_9m26_chk_br", None, None, None, "應為 0", "Hist 頁調節"], [None, "0.000"])
    row("plchk", ["九個月與 FY2025 損益檢查（營收 − 營業成本 − 營業費用 − 營業損益）", "=h_9m26_chk_pl", "=h_chk_pl_25", None, None, "皆應為 0", "Hist 頁"], [None, "0.000", "0.000"])
    row("sbcm", ["FY2026E GAAP 營業利益率 vs Non-GAAP 營業利益率", "=" + P("ebitg", "E") + "/" + P("rev", "E"), "=" + P("ngm", "E"), None, None, '="差 "&TEXT((C{r}-B{r})*100,"0.0")&" 個百分點，主要為股票薪酬 "&TEXT(%s/%s,"0.0%%")&"、重組 "&TEXT(%s/%s,"0.0%%")&" 與攤銷（占營收）"' % (P("sbcx", "E"), P("rev", "E"), P("rsx", "E"), P("rev", "E")), ""], [None, "0.0%", "0.0%"])
    r += 1
    head("4. 同業可比性（Zscaler 已宣布被收購，只列對照、不計入中位；價格日各異，逐家取共用庫同批各檔中價格日最新者；皆 US GAAP；每組不足 8 家不做迴歸）", ["同業", "P/S（x）", "價格日", "距現價日交易日數", "是否逾期（超過 2 個交易日）", "會計口徑", "說明"])
    for k, tk, nm in PEERS:
        d = PEER_DATE[tk]; y, m_, dd = d.split("-")
        row("peer_" + k, [f"{nm}（{tk}）", "=ps_" + k, d, "=NETWORKDAYS(DATE(%s,%s,%s),px_date)-1" % (y, int(m_), int(dd)), '=IF(D{r}>2,"逾期","未逾期")', "US GAAP", "data/px/closes_%s.csv 收盤 × 股數÷TTM 營收（peer_ps.d/%s；股數與 TTM 營收見 peer_fundamentals_%s.csv）；成長率、利益率未取得同口徑，未調整" % (PXD, PXD, PXD)], [None, "0.00"])
    row("psmed", ["同業中位數（6 家）", "=ps_med", None, None, None, "", "調整係數見 RelHist（歷史相對倍數）；股權口徑，未加淨現金"], [None, "0.00"])
    row("net", ["Cloudflare（NET）現價 P/S", "=ps_net", PXC["date"], None, None, "US GAAP", '="為同業中位數的 "&TEXT(B{r}/B%d,"0.00")&" 倍；歷史 PS 讀數 "&TEXT(rel_ps,"0.00")' % (r - 1)], [None, "0.00"])
    r += 1
    head("5. Tokenomics 讀值（只讀快照，不自行估價）", ["項目", "值", None, None, None, "說明", "出處"])
    row("tkv", ["快照版本", TK["source"]["version"], "commit " + TK["source"]["commit"][:10], None, None, "", "software_ai/cloudflare/data/tokenomics_snapshot_v22.6.json"])
    row("tk1", ["P 取用層級每成功任務推論成本（市場價，US$/次）", "=TK!C18", None, None, None, "", "TK 頁"], [None, "0.0000"])
    row("tk2", ["P 對照：全成本（模型商自做成本下限，US$/次）", "=TK!C19", None, None, None, "", "TK 頁；只作對照"], [None, "0.0000"])
    row("tk3", ["U 取用層級每成功任務推論成本（市場價，US$/次）", "=TK!C20", None, None, None, "", "TK 頁"], [None, "0.0000"])
    row("tk4", ["FY2032 推論成本增量 ÷ 營業成本（情境 B）", "=" + P("infsh", "K"), None, None, None, "", "PL 頁"], [None, "0.000%"])
    r += 1
    head("6. DCF 股票薪酬加回讀數（只作對照，不進加權目標價）", ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明", "出處"])
    row("sb1", ["DCF（股票薪酬費用化，標準）目標價", "=Val!B%d" % V["scndcf"], "=Val!C%d" % V["scndcf"], "=Val!D%d" % V["scndcf"], "=Val!B%d" % V["tpdcf"], "標準規格：股票薪酬費用化、RONIC＝WACC", "Val 頁"], [None, "0.00", "0.00", "0.00", "0.00"])
    row("sb2", ["DCF（股票薪酬加回）每股價值（評價日）", "=Val!B%d" % V["vpsb"], "=Val!C%d" % V["vpsb"], "=Val!D%d" % V["vpsb"], None, "FCFF 與終端 NOPAT 都加回股票薪酬", "PL 頁"], [None, "0.00", "0.00", "0.00"])
    row("sb3", ["DCF（股票薪酬加回）目標價", "=Val!B%d" % V["scnsb"], "=Val!C%d" % V["scnsb"], "=Val!D%d" % V["scnsb"], "=Val!B%d" % V["tpsb"], '="加回後 "&TEXT(E{r},"0")&" 美元，"&IF(E{rm2}>0,"為標準 DCF 的 "&TEXT(E{r}/E{rm2},"0.0")&" 倍、","標準 DCF 為 0（負值取 0），")&"現價的 "&TEXT(E{r}/px,"0%")&"；股數未計未來發行，只作對照"', "Val 頁"], [None, "0.00", "0.00", "0.00", "0.00"])
    r += 1
    head("7. 費用結構的兩點迴歸（九個月 2026 對九個月 2025；只有兩個點，證據弱，用來判斷預測參數方向，不進模型）", ["項目", "9M 2025", "9M 2026", "斜率（變動比）", "固定（九個月）", "判讀", "說明"])
    row("rg1", ["Non-GAAP 營業費用（非 GAAP 毛利 − 非 GAAP 營業利益）", "=h_9m25_gp_ng-h_9m25_ngebit", "=h_9m26_gp_ng-h_9m26_ngebit", "=(C{r}-B{r})/(h_9m26_rev-h_9m25_rev)", "=C{r}-D{r}*h_9m26_rev", '="營業費用＝固定 "&TEXT(E{r}*4/3,"0")&"（年化）＋ "&TEXT(D{r},"0.000")&" × 營收"', "Derived"], [None, N0, N0, "0.000", N0])
    row("rg2", ["Non-GAAP 毛利率", "=h_9m25_gp_ng/h_9m25_rev", "=h_9m26_gp_ng/h_9m26_rev", None, None, '="九個月毛利率由 "&TEXT(B{r},"0.0%")&" 降到 "&TEXT(C{r},"0.0%")', "免費轉付費流量成本、第三方技術服務、機房與 AI 推論（公司說明，Interested-party）"], [None, "0.0%", "0.0%"])
    row("rg3", ["隱含 FY2032 核心 Non-GAAP 營業利益率（毛利率維持九個月 2026 水準、固定費用年化、情境 B 營收；對照模型核心率，不含 AI 淨效果）", "=C{rg2}-D{rg1}-E{rg1}*4/3/PL!K%d".replace("{rg2}", str(r - 1)).replace("{rg1}", str(r - 2)) % R["rev"], "=" + P("nmeff", "K"), "=" + P("ngm", "K"), None, '="迴歸隱含 "&TEXT(B{r},"0.0%")&"，模型核心率 "&TEXT(C{r},"0.0%")&"（差 "&TEXT((B{r}-C{r})*100,"0.0")&" 個百分點，模型較保守）；含 AI 淨效果後模型 non-GAAP 營業利益率 "&TEXT(D{r},"0.0%")', "毛利率若續降，迴歸值下修；D 欄為含 AI 淨效果的模型值"], [None, "0.0%", "0.0%", "0.0%"])
    row("rg4", ["股票薪酬（含雇主稅）：固定＋變動", "=h_9m25_sbc", "=h_9m26_sbc", "=(C{r}-B{r})/(h_9m26_rev-h_9m25_rev)", "=C{r}-D{r}*h_9m26_rev", '="股票薪酬＝固定 "&TEXT(E{r}*4/3,"0")&"（年化）＋ "&TEXT(D{r},"0.000")&" × 營收；FY2032 隱含占營收 "&TEXT(E{r}*4/3/PL!K%d+D{r},"0.0%%")&"，模型 "&TEXT(PL!K%d/PL!K%d,"0.0%%")' % (R["rev"], R["sbcx"], R["rev"]), "兩點迴歸；年降 0.7 個百分點只靠 9M 2025 對 9M 2026 兩點，FY2022–FY2025 占營收持平（調節項口徑約 22%、現金流量表口徑約 21%；Hist），不是保守取值；歷史迴歸延伸見 7b 與 Sens hist_reg"], [None, N0, N0, "0.000", N0])
    r += 1
    head("7b. 五年實績迴歸（non-GAAP 成本＋股票薪酬 對營收；FY2021–FY2025 加 TTM 共 6 點；核對者建議項，Derived）", ["期間", "營收（US$M）", "non-GAAP 成本＋股票薪酬（US$M）＝營收 − non-GAAP 營業利益 ＋ 股票薪酬", "占營收", None, "判讀", "說明"])
    p0 = r
    for lab, y in (("FY2021", "h_rev_21"), ("FY2022", "h_rev_22"), ("FY2023", "h_rev_23"), ("FY2024", "h_rev_24"), ("FY2025", "h_rev_25")):
        yy = y[-2:]
        row("hp" + yy, [lab, "=h_rev_" + yy, "=h_rev_%s-h_ngebit_%s+h_sbc_%s" % (yy, yy, yy), "=C{r}/B{r}", None, None, "Hist 頁；non-GAAP 營業利益與股票薪酬為公司自訂調節（Interested-party）"], [None, N0, N0, "0.0%"])
    row("hpTT", ["TTM（至 2026-09-30）", "=h_ttm_rev", "=h_ttm_rev-h_ttm_ngebit+h_ttm_sbc", "=C{r}/B{r}", None, None, "FY2025 − 9M 2025 ＋ 9M 2026"], [None, N0, N0, "0.0%"])
    p5 = r - 1
    rev32 = "PL!K%d" % R["rev"]
    for key, lab, a0 in (("rga", "固定＋變動迴歸：FY2021 至 TTM（6 點）", p0), ("rgb", "固定＋變動迴歸：FY2023 至 TTM（4 點）", p0 + 2)):
        row(key, [lab, "=SLOPE(C%d:C%d,B%d:B%d)" % (a0, p5, a0, p5), "=INTERCEPT(C%d:C%d,B%d:B%d)" % (a0, p5, a0, p5), "=1-(C{r}+B{r}*%s)/%s" % (rev32, rev32), None,
                  '="成本＋股票薪酬＝固定 "&TEXT(C{r},"0.0")&" ＋ "&TEXT(B{r},"0.000")&" × 營收；變動率"&IF(B{r}>1,"大於 1：含股票薪酬的層級沒有可觀察的規模經濟（營收每增 1 元，成本與股票薪酬增加超過 1 元）","小於 1：有規模經濟")&"；延伸到模型 FY2032 營收 "&TEXT(%s,"#,##0")&"，隱含 GAAP EBIT 率（近似，未含攤銷與重組）"&TEXT(D{r},"0.0%%")&"，模型 "&TEXT(PL!K%d/%s,"0.0%%")' % (rev32, R["ebitg"], rev32),
                  "B 欄＝變動率（斜率），C 欄＝固定（截距，US$M），D 欄＝FY2032 隱含利益率。只有 4–6 個點，證據弱；用來檢驗模型改善幅度是否比歷史樂觀，不進模型（Sens 有一案：hist_reg）"], [None, "0.000", "0.0", "0.0%"])
    r += 1
    head("8. 風險登錄（未建模或只在 Sens 的尾端風險）", ["風險", "是否建模", "理由", None, None, "觀察指標", None])
    for a, b, c_, d in [
        ("通路夥伴占營收約 31%（SaaStr 引逐字稿，二手），部分協議可 90 天通知終止", "Sens（通路夥伴流失輸入：FY2028 一次性損失 0–10% 受保護單位）", "夥伴別占比未揭露", "10-K Item 1 通路集中度；大客戶營收占比"),
        ("毛利率持續下降（九個月 non-GAAP 毛利率 76.2%→72.8%）", "只在「核心營業利益率改善」低案（全期持平）", "管理層稱 Workers 平台未針對毛利最佳化（簡報投影片 170）", "季度 non-GAAP 毛利率；GPU 利用率（公司稱 70–80%，Interested-party）"),
        ("AI 運算與機房承諾：2026-10 新簽 461.1（3–10 年，未折現）；FY2026 網路資本支出指引 14%–15%", "Sens（資本支出占營收高案 18%）", "承諾與使用量的對應未揭露", "資本支出率、承諾餘額"),
        ("重組後執行風險：約 20% 人力（>1,100 人）裁減，計畫上限 165，已列 161.7", "否（Q4 重組費用 3.3 在 In 頁）", "對收入影響無量測", "Q4 與 FY2027 的銷售產能、淨留存率（Q3 122%）"),
        ("2030 年可轉債（換股價約 247.67）已價內；2031 年票換股價 496.94 價外；零息", "以本金視為債務，不計稀釋", "capped call 上限 469.73／854.12 高於現價，抵銷稀釋；上限以上才有淨稀釋", "票據公允價值（2030 年票 3,153.1）；轉換或贖回公告"),
        ("AI 模型商或超大規模雲端內建基礎安全、CDN 與代理流量管控，價格侵蝕高於基準", "情境 C", "無直接量測", "代理身分產品採用、價格公告"),
        ("非人類流量不轉為付費用量（多為封鎖、不另收費）", "情境 C（代理工作負載乘數 25%）", "公司稱 2026 年 5 月起非人類流量超過人類；付費轉換無揭露", "pay-per-crawl 與付費代理流量營收揭露（未找到）"),
        ("營收成長與估值高度依賴持續 30%% 以上成長；現價 P/S 約 %.1f 倍，同業中位 %.1f 倍" % (PSJ["companies"]["cloudflare"]["own_ps"], PSG["peer_median_ps"]), "反向 DCF 與 Comparable 相對倍數", "估值回歸不是模型輸出而是風險", "年增率、大客戶數增速、淨留存率"),
    ]:
        row("risk", [a, b, c_, None, None, d, None])
    ws.column_dimensions["A"].width = 78
    for c in "BCDE": ws.column_dimensions[c].width = 18
    ws.column_dimensions["F"].width = 60; ws.column_dimensions["G"].width = 60
    for rr in range(3, r):
        for cc in range(1, 8):
            cell = ws.cell(rr, cc)
            if isinstance(cell.value, str) and "{r" in cell.value:
                cell.value = cell.value.replace("{rm1}", str(rr - 1)).replace("{rm2}", str(rr - 2)).replace("{r}", str(rr))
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

# 公式型基準值的近似數值（只用來判斷低／高案是否與基準相同；實際重算用 In 頁公式）
BASEVAL = {"nm_q4": 186.5 / 875.5, "nm_st": (137.084 + 186.5) / (782.513 + 875.5), "q4_g": 875.5 / 614.507 - 1, "cc_ry": 1125.0, "sbc_q4": 174.103 / 782.513 - 0.017751, "sbc_pct": 0.210232 - 0.017751, "ptax": 0.017751, "amort_run": 36.864, "ysd": 0.039, "dep_pct": 0.0787, "cx_pct": 0.14, "nwc_r": 0.14}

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
        except Exception: bv = BASEVAL.get(k)
        if k in BASEVAL: bv = BASEVAL[k]
        has_lo = lo is not None and lov != bv
        has_hi = hi is not None and hiv != bv
        if not (has_lo or has_hi): continue
        setting = f"{k} 取 {'低' if has_lo else ''}{'、' if has_lo and has_hi else ''}{'高' if has_hi else ''}值"
        if k == "tv_alt": setting += "（ext_on＝1 且 ext_cx＝1 時與基準同值，設計使然：FY2037 FCFF＝NOPAT×(1−g÷RONIC)，FCFF 型終值與 NOPAT 型終值相等；不是沒跑）"
        if k in ("g_px", "P_tier", "ovh", "g_tok"): setting += "（高案為上界：只動成本一邊，未連動價格與路由）"
        out.append((item, k, setting, {k: lov} if has_lo else None, {k: hiv} if has_hi else None))
    b = {k: [it for it in IN if it[0] == k][0][4] for k in ("n32_B", "m32_B", "e32_B", "k32_B", "w32_B", "ue32_B", "mk_B")}
    cs = {}
    for k in ("n32", "m32", "e32", "k32", "w32", "ue32", "mk"):
        for L in "AC": cs[f"{k}_{L}"] = b[f"{k}_B"]
    out.append(("三情境 AI 參數同時取情境 B（情境分化歸零）", "scn_collapse", "n32、m32、e32、k32、w32、ue32、mk 的情境 A、C 都設成情境 B 的值", cs, None))
    out.append(("股票薪酬口徑回復前一版（雇主薪資稅併入股票薪酬、sbc_term 視為含雇主稅；ptax＝0）", "sbc_basis_old", "ptax 取 0（G14 第 2 條第 6 點的撤回方式；拆解用）", {"ptax": 0.0}, None))
    out.append(("只加延伸期：股票薪酬不收斂、資本支出維持 FY2032 比率", "ext_only", "sbc_conv 0、ext_cx 0 同時取（ext_on 基準 1；拆解用，G13b 第 3 節）", {"sbc_conv": 0.0, "ext_cx": 0.0}, None))
    out.append(("費用率全期持平（核心營業利益率不再改善、股票薪酬占營收不再下降）", "flat_cost", "nm_up 0、sbc_dn 0 同時取（下緣）", {"nm_up": 0.0, "sbc_dn": 0.0}, None))
    out.append(("歷史迴歸延伸（5 年實績迴歸：成本＋股票薪酬變動率 > 1，FY2032 GAAP EBIT 率約 −3%）", "hist_reg", "nm_up 0.0062、sbc_dn 0.0044 同時取（基準的 62%；校準使情境 B FY2032 GAAP EBIT 率約 −3.0%，對照 Recon 7b 迴歸延伸 −3.0%）；下緣，比全期持平案（約 −9.5%）寬鬆、比基準（數值見 PL 頁）保守", {"nm_up": 0.0062, "sbc_dn": 0.0044}, None))
    out.append(("最樂觀疊加（費用率改善加快、折現率下調、終值替代法同時取）", "best_stack", "nm_up 0.02、sbc_dn 0.012、wacc_adj −0.01、tv_alt 1 同時取；只有高案，用來檢驗 DCF 偏低是否為單一輸入造成（G3 第 3 條）", None, {"nm_up": 0.02, "sbc_dn": 0.012, "wacc_adj": -0.01, "tv_alt": 1.0}))
    out.append(("核心成長偏低（次年營收 ÷ Q4 年化 1.15；FY2024 水準）與偏高（1.22；FY2026 水準）", "core_gr", "gu_27、gb_27 同時取 0.29／0.38 或 0.365／0.455", {"gu_27": 0.29, "gb_27": 0.38}, {"gu_27": 0.365, "gb_27": 0.455}))
    out.append(("核心成長偏低且不計 CPU 運算合約", "low_combo", "gu_27 0.29、gb_27 0.38、cc_on 0 同時取", {"gu_27": 0.29, "gb_27": 0.38, "cc_on": 0.0}, None))
    dbm = PSG["db_last_quarter"]["median"]
    out.append(("同業 P/S＝資料庫最近一季中位（對照）", "ps_db", f"六家同業 P/S 都取共用庫最近一季中位 {dbm:.2f}（季末 {PSG['db_last_quarter']['q']}，僅 {PSG['db_last_quarter']['n_peers']} 家有值）", {f"ps_{k}": dbm for k, _, _ in CPEERS}, None))
    out.append(("歷史相對倍數：PS 單獨（共用庫）", "rel_ps_only", "rel_adj 取 PS 讀數", None, {"rel_adj": RELG["sens"]["ps_only"]}))
    out.append(("歷史相對倍數：PSG 單獨（共用庫）", "rel_psg_only", "rel_adj 取 PSG 讀數", None, {"rel_adj": RELG["sens"]["psg_only"]}))
    out.append(("歷史相對倍數：成長比兩邊都用過去四季", "rel_today", "rel_adj 取 %.2f（成長比 %.2f；基準為目標日口徑 %.2f）" % (RELG["today"]["base"], RELG["today"]["value"], RELG["growth_ratio"]["value"]), {"rel_adj": RELG["today"]["base"]}, None))
    out.append(("歷史相對倍數：停在現況", "rel_now", "rel_adj 取現價日 NET P/S ÷ 同業中位 %.2f" % RELG["rel_now"], None, {"rel_adj": RELG["rel_now"]}))
    out.append(("價格與成本聯動（路由到便宜模型）", "cost_link", "P_tier 取 1（最低層級）且 g_px 取低值；低案＝聯動降本，高案＝層級 3 且單價不降", {"P_tier": 1.0, "g_px": -0.5}, {"P_tier": 3.0, "g_px": 0.0}))
    return out


# ====================================================================== Sens
def sensitivity(wb, ws, V, sens, fp, rec_tp, build_id):
    ws["A1"] = "Sens — 敏感度：一次動一個輸入，整本重算（LibreOffice）後記錄目標價；本頁為建置快照，不是活公式"
    ws["A2"] = "讀法：低案、高案＝In 頁敏感度低、敏感度高欄；加權目標價＝DCF 與 Comparable（P/S）依 w 加權。群組案「三情境 AI 參數同時取情境 B」說明情境分化的貢獻。每 MW 持有成本群組不適用：本模型不讀 Tokenomics 每 MW 持有成本。"
    ws["A3"] = "build_id"; ws["D3"] = build_id
    ws["A4"] = "模型狀態"
    ws["A5"] = "輸入指紋（敏感度重算時記錄；In 頁 D 至 F 欄數值合計）"; ws["D5"] = fp
    ws["A6"] = "輸入指紋（即時）"; ws["D6"] = f"=SUM(In!D4:F{INLAST})"
    ws["A7"] = "基準加權目標價（敏感度重算時記錄）"; ws["D7"] = rec_tp
    ws["A8"] = "基準加權目標價（即時）"; ws["D8"] = f"=Val!B{V['tp']}"
    ws["D4"] = '=IF(AND(ISNUMBER(D5),ISNUMBER(D7),ABS(D6-D5)<=0.000001*MAX(1,ABS(D5)),ABS(D8-D7)<0.005),"CURRENT","STALE")'
    ws["A9"] = "WACC 加減、永續成長率、β、股權風險溢酬、資本支出、終值替代法、股票薪酬占營收下降路徑、營運資金比、用量占比、通路夥伴流失都在下表各有一列；DCF 單法與 Comparable 單法並列。"
    hdr = 11
    for j, h in enumerate(["案例", "設定", "鍵", "低案加權目標價", "高案加權目標價", "低案 DCF 目標價", "高案 DCF 目標價", "低案 Comparable 目標價", "高案 Comparable 目標價", "低案評等（加權目標價相對現價）", "高案評等（加權目標價相對現價）"]): ws.cell(hdr, 1 + j, h).font = BOLD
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
                    cl_ = "D" if j == 0 else "E"
                    ws.cell(r, 10 + j, "=" + tier_f(f"({cl_}{r}/px-1)"))
        r += 1
    last = r - 1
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
    ws.cell(r + 1, 1, "未涵蓋說明：he_all（IF_HoldEcon 四世代）不適用本模型；cons_tp 低高值只作對照，不進模型；日期與歷史實績輸入無區間。")
    # ---- 延伸期拆解（G13b）：三情境 DCF 企業價值與目標價；除基準與加回對照列外為整本重算快照
    r2 = r + 4
    ws.cell(r2, 1, "延伸期拆解（G13b）：三情境 DCF 企業價值（原始讀數，未加下限）與目標價；基準與加回對照列為活公式，其餘為整本重算快照").font = BOLD
    for j, h in enumerate(["讀法", "設定", "DCF 企業價值 情境 A（US$M）", "情境 B", "情境 C", "DCF 目標價（三情境加權）", "加權目標價", "評等（加權目標價相對現價）"]): ws.cell(r2 + 1, 1 + j, h).font = BOLD
    idx = {k: i for i, (_, k, _, _, _) in enumerate(cases)}
    ext_rows = {}
    spec_rows = [("前一版（ext_on＝0；終值接 FY2032 年底）", "ext_on＝0", "ext_on", "low", "ext_on"), ("只加延伸期（sbc_conv＝0、ext_cx＝0）", "ext_on＝1、sbc_conv＝0、ext_cx＝0", "ext_only", "low", "ext_only"), ("加延伸期與資本支出規則（sbc_conv＝0、ext_cx＝1）", "ext_on＝1、sbc_conv＝0、ext_cx＝1", "sbc_conv", "low", "sbc_conv"),
                 ("收斂到 15%（sbc_term 高）", "sbc_term＝15%", "sbc_term", "high", "t15"), ("收斂到 11.5%（基準）", "ext_on＝1、sbc_conv＝1、sbc_term＝11.5%、sbc_cash＝0", None, None, "base"),
                 ("收斂到 8%（sbc_term 低）", "sbc_term＝8%", "sbc_term", "low", "t8"), ("收斂到 11.5%，下降部分一半改發現金（sbc_cash＝0.5）", "sbc_cash＝0.5", "sbc_cash", "high", "cash"),
                 ("收斂到 11.5%，資本支出不收斂（ext_cx＝0）", "ext_cx＝0", "ext_cx", "low", "cx0"),
                 ("終值以最後一年期中折現（前一版慣例；G14 對照）", "tv_mid＝1（折現年數 FY2037 期中 10.75 年）", "tv_mid", "high", "tv_mid"),
                 ("股票薪酬口徑回復前一版（雇主稅併入股票薪酬；G14 對照）", "ptax＝0", "sbc_basis_old", "low", "sbc_basis_old"),
                 ("股票薪酬加回（對照；明確期、延伸期與終值都加回）", "DCF 改用加回版 FCFF", "ab", None, "ab")]
    for n, (lab, st, key, side, nm) in enumerate(spec_rows):
        rr = r2 + 2 + n; ext_rows[nm] = rr
        ws.cell(rr, 1, lab); ws.cell(rr, 2, st)
        if key == "ab":
            ws.cell(rr, 6, f"=Val!B{V['tpsb']}").number_format = "#,##0.00"
            ws.cell(rr, 7, f"=w_dcf*Val!B{V['tpsb']}+(1-w_dcf)*Val!B{V['tpcmp']}").number_format = "#,##0.00"
        elif key is None:
            for j, col in enumerate("BCD"): ws.cell(rr, 3 + j, f"=Val!{col}{V['d_ev']}").number_format = "#,##0"
            ws.cell(rr, 6, f"=Val!B{V['tpdcf']}").number_format = "#,##0.00"; ws.cell(rr, 7, f"=Val!B{V['tp']}").number_format = "#,##0.00"
        elif sens:
            o = sens["cases"][idx[key]][side]
            for j in range(3): ws.cell(rr, 3 + j, o["ev"][j]).number_format = "#,##0"
            ws.cell(rr, 6, o["dcf"]).number_format = "#,##0.00"; ws.cell(rr, 7, o["tp"]).number_format = "#,##0.00"
        ws.cell(rr, 8, "=" + tier_f(f"(G{rr}/px-1)"))
    ws._ext = ext_rows; ws._ext_hdr = r2
    # ---- v0.5 影響拆解（整本重算快照；最後一列為活公式）
    r3 = r2 + 2 + len(spec_rows) + 2
    ws.cell(r3, 1, "v0.5 影響拆解（各步整本重算快照，每步在前一步上只改一件事；「本版」列為活公式）").font = BOLD
    for j, h in enumerate(["步驟", "設定", "DCF 目標價", "Comparable 目標價", "加權目標價", "上檔空間（對該步現價）", "評等", "DCF 企業價值 情境 A（US$M）", "情境 B", "情境 C", "該步現價"]): ws.cell(r3 + 1, 1 + j, h).font = BOLD
    for n, (k, lab, st, _) in enumerate(V05_STEPS + [("new", "＋每股改除以目標時點基本股數＝本版", "cmp_sh＝0", None)]):
        rr = r3 + 2 + n
        ws.cell(rr, 1, lab); ws.cell(rr, 2, st)
        if k == "new":
            ws.cell(rr, 3, f"=Val!B{V['tpdcf']}"); ws.cell(rr, 4, f"=Val!B{V['tpcmp']}"); ws.cell(rr, 5, f"=Val!B{V['tp']}")
            for j, col in enumerate("BCD"): ws.cell(rr, 8 + j, f"=Val!{col}{V['d_ev']}").number_format = "#,##0"
            ws.cell(rr, 11, "=px")
        elif sens and sens.get("v05"):
            o = sens["v05"][k]
            ws.cell(rr, 3, o["dcf"]); ws.cell(rr, 4, o["cmp"]); ws.cell(rr, 5, o["tp"])
            for j in range(3): ws.cell(rr, 8 + j, o["ev"][j]).number_format = "#,##0"
            ws.cell(rr, 11, o["px"])
        for c in (3, 4, 5, 11): ws.cell(rr, c).number_format = "#,##0.00"
        ws.cell(rr, 6, f"=E{rr}/K{rr}-1").number_format = "+0.0%;-0.0%"; ws.cell(rr, 7, "=" + tier_f(f"F{rr}"))
    ws.cell(r3 + 3 + len(V05_STEPS), 1, "前一版列由 v0.4 的同業法在本版公式上重算；營收、費用、折現率與合約的輸入兩版相同，所以 DCF 目標價不變。")
    ws.column_dimensions["A"].width = 60; ws.column_dimensions["B"].width = 46
    for c in "DEFGHIJK": ws.column_dimensions[c].width = 16
    ws._t0 = t0


# ====================================================================== README
def _ver_text():
    return ("v0.5（2026-12-24）：同業法四處改口徑，DCF 不變。(1) Zscaler 已宣布被 CrowdStrike 以全股票收購，股價跟著收購方走，移出同業並重算歷史。(2) 相對倍數裡的成長比，兩邊都改成目標日往前四季；本公司只算核心營收，不含 CPU 運算合約。"
            "(3) 每股除以目標時點的基本流通股數，和同業市值同口徑。(4) 係數夾在自身近 20 季範圍。影響拆解見 Sens 頁。前一版：" + _ver_text_v04())

def _ver_text_v04():
    # 本版說明（靜態文字，不隨每週換價改寫）＋ v0.3 以前的歷史段（data/readme_history_v03.txt，2026-12-18 收盤時凍結）
    return ("v0.4（2026-12-24）：(1) 加入 2026 年 12 月 10 日簽約的 CPU 運算合約（79 億美元、七年、單一 AI 公司客戶）：2027 下半年營收 250、2028 年起每年 1,125 百萬美元，資本支出 2,300 百萬美元；營業利益率 55% 是假設（44%–65%）。"
            "同業法不對合約套軟體業 P/S，只加合約現值。(2) 第四季改用公司 12 月 14 日上調後的指引（營收 875–876、非 GAAP 營業利益 186–187）。(3) 核心營收 FY2027 年增約 38%：公司自己三年的「次年營收 ÷ 前一年第四季年化」是 1.15–1.22，取 1.18。前版約 1.156，第四季基期上調後若成長率不動會降到 1.12。"
            "(4) 核心營業利益率起點改用裁員後的 2026 下半年（19.5%），前版用全年平均。(5) 股數扣除共同創辦人的市值條件 PSU 0.350 百萬股。影響拆解見 Sens 頁。"
            "前一版（以下為 2026-12-18 收盤時凍結的歷史文字）：" + open(os.path.join(HERE, "data", "readme_history_v03.txt"), encoding="utf-8").read().strip())

def readme(wb, ws, RW, V, build_id, sens):
    R = RW["PL"]
    ws["A1"] = f"{build_id}｜Cloudflare（NET）個股模型 v{VER}｜命題（原型 P 按防護範圍計價；開發者平台與代理流量比照原型 U 按用量計價）＋營收線 → 損益表｜FCFF DCF 與同業 P/S 各半"
    pr = "Recon!E%d:E%d" % (RW_RC["peer_zs"], RW_RC["peer_s"])
    ws["A2"] = ('="資料截止日 "&TEXT(data_date,"yyyy-mm-dd")&"；成品日 2026-12-24；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"；無風險利率 "&TEXT(rf_date,"yyyy-mm-dd")&"，與現價日相差 "&(NETWORKDAYS(rf_date,px_date)-1)&" 個交易日，"&IF(NETWORKDAYS(rf_date,px_date)-1>2,"逾期，不動","未逾期")&"；同業 P/S ' + PEERTXT + '，其中 "&COUNTIF(%s,"逾期")&" 家逾期（相差超過 2 個交易日），讀共用庫 peer_ps_' + PXD + '_cloudflare.json，逐家日期見 Recon 第 4 節；賣方共識（2026-11-09）、β 兩來源與管理層目標見各列日期，本版未更新"') % pr
    rows = {}
    def put(key, f):
        r = put.r; rows[key] = r; put.r += 1
        ws.cell(r, 1, f)
    put.r = 4
    v = lambda k, c="B": f"Val!{c}{V[k]}"
    tx = lambda ref, f: f'TEXT({ref},"{f}")'
    put("hero", '="估值評等"&' + v("vrate") + '&"；投資建議"&' + v("rec") + '&"。加權目標價 "&' + tx(v("tp"), "0") + '&" 美元對現價 "&' + tx(v("px"), "0.00") + '&" 美元（"&TEXT(px_date,"yyyy-mm-dd")&" 收盤）"&' + tx(v("up"), "+0%;-0%") + '&"；DCF "&' + tx(v("tpdcf"), "0") + '&"、Comparable（P/S）"&' + tx(v("tpcmp"), "0") + '&"、賣方共識 "&' + tx("cons_tp", "0") + '&"。條件：核心營業利益率每年改善 "&TEXT(nm_up*100,"0.0")&" 個百分點、股票薪酬占營收每年降 "&TEXT(sbc_dn*100,"0.0")&" 個百分點（歷史規模經濟，Sens 有全期持平案）；"&IF(RevDCF!B{m1}>1,"反向 DCF 無解（所需營業利益率 "&TEXT(RevDCF!B{m1},"0%")&"，超過 100%）","現價隱含核心非 GAAP 營業利益率起點 "&TEXT(RevDCF!B{m1},"0%")&"（模型 "&TEXT(RevDCF!B{m0},"0.0%")&"）")&"。"')
    put("rec", '="上檔空間 "&' + tx(v("up"), "+0%;-0%") + '&"：DCF 貢獻 "&' + tx(v("attr_d"), "+0%;-0%") + '&"、同業中位倍數 "&' + tx(v("attr_c1"), "+0%;-0%") + '&"、歷史相對倍數調整 "&' + tx(v("attr_c2"), "+0%;-0%") + '&"（三段相加）。DCF（RONIC＝WACC）假設無持續競爭優勢，Comparable 以同業倍數隱含優勢延續，兩法假設相反。失效條件：核心營收 2027 年成長明顯高於基準（約 38%）且費用率改善快於基準，或股票薪酬占營收快速下降。"')
    put("t1", '="命題：AI 讓攻擊面與流量從人擴大到代理（非人類流量）。P：防護範圍訂閱營收 ＝ 受保護單位 × 每單位營收，代理身分是新增單位；U：開發者平台與代理流量按用量計價。問題是 AI 帶來的營收增量是否大於定價侵蝕與推論成本，並撐起現價。"')
    put("t2", '="營收線：官方只揭露單一應報導分部的合併營收（地區別為唯一官方拆分）；防護範圍訂閱型與用量型為模型子列，用量占比是 Assumed（公司不拆分，Workers 營收不單獨揭露）。"')
    put("t3", '="未做先驗；受保護單位數、每單位年價、模組數、用量占比公司不揭露，只作比例尺或區間（Assumed）。公司指引與賣方預估為 Interested-party；本版只有第四季（季末前兩週更新的指引）與 CPU 運算合約的金額、時程、資本支出採用公司說法，其餘只作對照。"')
    put("a1", '="問題一：AI 增量是否大於侵蝕與推論成本？答：情境 B 下 FY2032 AI 淨效果（增量 − 侵蝕 − 推論成本）為 "&TEXT(PL!K' + str(R["ainet"]) + ',"#,##0")&" 百萬美元（情境 A "&TEXT(PL_A!K' + str(R["ainet"]) + ',"#,##0")&"、情境 C "&TEXT(PL_C!K' + str(R["ainet"]) + ',"#,##0")&"）；推論成本增量占營業成本 "&TEXT(PL!K' + str(R["infsh"]) + ',"0.0%")&"（約占營收 "&TEXT(PL!K' + str(R["dinf"]) + '/PL!K' + str(R["rev"]) + ',"0.0%")&"），小於 AI 營收增量，也小於定價侵蝕與被替代損失，但不可忽略；結果主要由代理身分數、加購、代理工作負載乘數與侵蝕這些 Assumed 決定。"')
    put("a2", '="問題二：現價要求什麼？答：DCF 單法下，"&RevDCF!B{note}&"現價隱含 EV 為 FY2027E 營收的 "&TEXT(RevDCF!B{evs},"0.0")&" 倍。這是模型輸出，不是獨立證據。"')
    put("a3", '="問題三：與管理層目標的差距？答：模型情境 B 的 FY2028 核心營收（不含 CPU 運算合約）為 "&TEXT(PL!G' + str(R["revc"]) + '/1000,"0.0")&" 十億美元，管理層目標「2028 年底前年化營收 "&TEXT(t_rev28/1000,"0.0")&" 十億美元」（年化口徑，推定；Interested-party，不校準）；FY2032 non-GAAP 營業利益率（含 AI 淨效果）"&TEXT(PL!K' + str(R["ngm"]) + ',"0.0%")&"，管理層長期模型 "&TEXT(t_om,"0%")&"（口徑未標）。"')
    put("o1", '="1. 評等主要由估值決定：加權目標價 "&' + tx(v("tp"), "0.00") + '&" 美元、上檔空間 "&' + tx(v("up"), "+0.0%;-0.0%") + '&"（收支關卡"&' + v("gtxt") + '&"，FY2027–FY2031 自由現金流合計 "&' + tx(v("gate"), "#,##0") + '&" 百萬美元）；DCF "&' + tx(v("tpdcf"), "0") + '&"、Comparable "&' + tx(v("tpcmp"), "0") + '&" 美元，兩者"&IF(MAX(' + v("tpdcf") + ',' + v("tpcmp") + ')<' + v("px") + ',"都低於","並非都低於")&"現價 "&' + tx(v("px"), "0.00") + '&" 美元。"')
    put("o2", '="2. DCF 偏低的主因是股票薪酬與 GAAP 利潤率：FY2032 股票薪酬（現金流量表口徑）占營收 "&TEXT(RevDCF!B{sbc},"0.0%")&"，GAAP EBIT 率 "&TEXT(PL!K' + str(R["ebitg"]) + '/PL!K' + str(R["rev"]) + ',"0.0%")&"；延伸期末 FY2037 收斂到 "&TEXT(PL!G' + str(R["x_s"]) + ',"0.0%")&" 後為 "&TEXT(PL!G' + str(R["x_ebm"]) + ',"0.0%")&"，情境 B 企業價值 "&TEXT(' + v("d_ev", "C") + ',"#,##0")&" 百萬美元；加回後 DCF（對照）"&TEXT(' + v("tpsb") + ',"0")&" 美元。"')
    put("o3", '="3. 營收成長是真實的但可持續性是 Assumed：FY2026 營收年增 "&TEXT(PL!E' + str(R["rev"]) + '/h_rev_25-1,"0%")&"（九個月實績加 Q4 預測），Q3 年增 39%；模型 FY2027 營收 "&TEXT(PL!F' + str(R["rev"]) + '/1000,"0.00")&" 十億美元，"&Recon!F{rev}&"。"')
    put("o4", '="4. Comparable 主腿為同業 P/S：中位 "&TEXT(ps_med,"0.00")&" 倍（6 家，不含 Zscaler，' + PEERTXT + '）× 歷史相對倍數（PS 讀數 "&TEXT(rel_ps,"0.00")&"、PSG 讀數 "&TEXT(rel_psg,"0.00")&"，幾何平均 "&TEXT(rel_med,"0.00")&""&"），與 PS／PSG 相對值同口徑；Cloudflare 現價 P/S "&TEXT(ps_net,"0.0")&" 倍為同業中位的 "&TEXT(ps_rel_live,"0.0")&" 倍，歷史 PS 讀數 "&TEXT(rel_ps,"0.00")&" 倍。"&IF(rel_div=1,"兩讀數差異超過 30%，原因：成長比 "&TEXT(rel_gr,"0.00")&"。","")&"DCF 與 Comparable 落差 "&' + tx(v("gap_t"), "#,##0") + '&" 美元＝股票薪酬項 "&' + tx(v("gap_sbc"), "+#,##0;-#,##0") + '&"、淨現金項 "&' + tx(v("gap_nc"), "+#,##0;-#,##0") + '&"、相對倍數由現行回到歷史的重估 "&' + tx(v("gap_rr"), "+#,##0;-#,##0") + '&"、殘差 "&' + tx(v("gap_res"), "+#,##0;-#,##0") + '&"（Val 頁落差分解；P/S 主腿是股權口徑，不扣股票薪酬、不加淨現金）。"')
    put("o5", '="5. AI 推論成本是次要但不可忽略的項目：FY2032 推論成本增量占營業成本 "&TEXT(PL!K' + str(R["infsh"]) + ',"0.0%")&"；全成本對照（模型商自做的下限）占 "&TEXT(PL!K' + str(R["infsh2"]) + ',"0.0%")&"。可證偽指標：non-GAAP 毛利率走勢（九個月 2026 "&TEXT(h_9m26_gp_ng/h_9m26_rev,"0.0%")&"，上年同期 "&TEXT(h_9m25_gp_ng/h_9m25_rev,"0.0%")&"）。"')
    put("drv", '="驅動因子：防護範圍營收 ＝ 受保護單位 ×（R0 ×（1 − 侵蝕 ＋ 加購 ＋ 代理身分數 × 代理單價比））；用量營收 ＝ 核心用量基礎 ×（1 ＋ 代理乘數 − 被替代 ＋ 推論轉售）；兩項相加為合併營收；FY2026E＝前九個月實績＋Q4 預測。"')
    se = wb["Sens"]._ext
    sx = lambda k, c: f"Sens!{c}{se[k]}"
    put("ver", _ver_text())
    ps_hi = RELG["sens"]["ps_high"]
    put("dx", '="合理性關卡診斷（G3 第 3 條）：DCF 目標價 "&' + tx(v("tpdcf"), "0.0") + '&" 美元為現價的 "&TEXT(' + v("tpdcf") + '/' + v("px") + ',"0%")&"，企業價值（情境 B）"&TEXT(' + v("d_ev", "C") + ',"#,##0")&" 百萬美元"&IF(' + v("d_ev", "C") + '<0,"為負","為正")&"，評等"&' + v("vrate") + '&"；觸發條件：DCF 目標價低於現價 25%（"&IF(' + v("tpdcf") + '/' + v("px") + '<0.25,"是","否")&"）、情境 B 企業價值為負（"&IF(' + v("d_ev", "C") + '<0,"是","否")&"）、評等為強力放空（"&IF(' + v("vrate") + '="強力放空","是","否")&"）。結論：經濟判斷（含股票薪酬的歷史實績沒有規模經濟），不是規格的結構性限制，也不是建模錯誤。依據：(1) 檢核：FY2026 營收對公司指引中點 "&TEXT(Recon!B{fyrev}/AVERAGE(Recon!C{fyrev},Recon!D{fyrev})-1,"+0.0%;-0.0%")&"、non-GAAP 營業利益 "&TEXT(Recon!B{fyng}/AVERAGE(Recon!C{fyng},Recon!D{fyng})-1,"+0.0%;-0.0%")&"，FY2027 核心營收（不含合約）對合約公布前的共識 "&TEXT(PL!F' + str(R["revc"]) + '/cons_rev27-1,"+0.0%;-0.0%")&"（FY2027 無公司指引）；調節與檢查列皆為 0；(2) DCF 偏低的機制：FY2032 GAAP EBIT 率只有 "&TEXT(PL!K' + str(R["ebitg"]) + '/PL!K' + str(R["rev"]) + ',"0.0%")&"（non-GAAP "&TEXT(PL!K' + str(R["ngm"]) + ',"0.0%")&" 減股票薪酬（現金流量表口徑）"&TEXT(PL!K' + str(R["sbcp"]) + ',"0.0%")&" 與雇主薪資稅 "&TEXT(ptax,"0.0%")&"），而 FY2032 營收年增仍有 "&TEXT(PL!K' + str(R["std_yoy"]) + ',"0%")&"；加延伸期（G13b）、股票薪酬占營收向 sbc_term 收斂後，FY2037 延伸期 EBIT 利益率（GAAP 口徑）情境 B "&TEXT(PL!G' + str(R["x_ebm"]) + ',"0.0%")&"（情境 A "&TEXT(PL_A!G' + str(R["x_ebm"]) + ',"0.0%")&"、情境 C "&TEXT(PL_C!G' + str(R["x_ebm"]) + ',"0.0%")&"），三情境 DCF 企業價值由不設延伸期（ext_on＝0；終值接 FY2032 年底）的 A／B／C "&TEXT(' + sx("ext_on", "C") + ',"#,##0")&"／"&TEXT(' + sx("ext_on", "D") + ',"#,##0")&"／"&TEXT(' + sx("ext_on", "E") + ',"#,##0")&" 變為 "&TEXT(' + v("d_ev", "B") + ',"#,##0")&"／"&TEXT(' + v("d_ev", "C") + ',"#,##0")&"／"&TEXT(' + v("d_ev", "D") + ',"#,##0")&" 百萬美元（Sens 延伸期拆解），情境 B 的現值構成：明確期現值 "&TEXT(' + v("d_pvx", "C") + ',"#,##0")&"、延伸期現值 "&TEXT(' + v("d_pvext", "C") + ',"#,##0")&"、永續價值現值 "&TEXT(' + v("d_pvtv", "C") + ',"#,##0")&"；明確期與延伸期現值合計 "&TEXT(' + v("d_pvx", "C") + '+' + v("d_pvext", "C") + ',"#,##0")&"，"&IF(' + v("d_pvx", "C") + '+' + v("d_pvext", "C") + '<0,"所以 DCF 腿的正值完全來自 FY2037 以後的永續價值假設","永續價值以外的現值已為正")&"（FY2032 資本支出占營收 "&TEXT(cx_pct,"0.0%")&" 高於折舊 "&TEXT(dep_pct,"0.0%")&"，延伸期走到 c37（ext_cx）使 FY2037 FCFF÷NOPAT 為 "&TEXT(PL!G' + str(R["x_fn"]) + ',"0.0%")&"；情境 B 的 FY2032 與 FY2037 FCFF 為 "&TEXT(PL!K' + str(R["fcff"]) + ',"#,##0")&" 與 "&TEXT(PL!G' + str(R["x_fcff"]) + ',"#,##0")&" 百萬美元）；DCF 偏低也不是終端年利益率被凍結造成：以 5 年實績對 non-GAAP 成本＋股票薪酬做固定＋變動迴歸（Recon 7b），FY2021 至 TTM 為固定 "&TEXT(Recon!C{rga},"0.0")&" ＋ "&TEXT(Recon!B{rga},"0.000")&" × 營收，FY2023 至 TTM 為固定 "&TEXT(Recon!C{rgb},"0.0")&" ＋ "&TEXT(Recon!B{rgb},"0.000")&" × 營收，變動率大於 1 代表含股票薪酬的 GAAP 層級沒有可觀察的規模經濟，延伸到 FY2032 的 GAAP EBIT 率約 "&TEXT(Recon!D{rga},"0.0%")&"（FY2023 起 "&TEXT(Recon!D{rgb},"0.0%")&"），模型 "&TEXT(PL!K' + str(R["ebitg"]) + '/PL!K' + str(R["rev"]) + ',"0.0%")&" 比歷史延伸樂觀（股票薪酬每年降 "&TEXT(sbc_dn*100,"0.0")&" 個百分點只靠 9M25 對 9M26 兩點；FY2022–FY2025 占營收持平，現金流量表口徑約 21%），歷史迴歸延伸為 Sens 一案（hist_reg）；(3) 費用率已依歷史規模經濟延伸（核心營業利益率每年改善 "&TEXT(nm_up*100,"0.0")&" 個百分點、股票薪酬占營收每年降 "&TEXT(sbc_dn*100,"0.0")&" 個百分點），最樂觀疊加（改善加快到每年 2 個百分點、WACC 降 1 個百分點、終值替代法）DCF 也只有 "&TEXT(IFERROR(INDEX(Sens!G:G,MATCH("best_stack",Sens!C:C,0)),0),"0.0")&" 美元，所以不是單一輸入造成；(4) 反向 DCF："&RevDCF!B{note}&"現價隱含 EV 為 FY2027E 營收的 "&TEXT(RevDCF!B{evs},"0.0")&" 倍；(5) 股票薪酬加回的 DCF 對照也只有 "&TEXT(' + v("tpsb") + ',"0")&" 美元，Comparable（P/S）"&' + tx(v("tpcmp"), "0") + '&" 美元"&IF(' + v("tpcmp") + '<' + v("px") + ',"也低於","高於")&"現價；現價 P/S "&TEXT(ps_net,"0.0")&" 倍為同業中位的 "&TEXT(ps_rel_live,"0.0")&" 倍，歷史 PS 相對值讀數 "&TEXT(rel_ps,"0.00")&"、歷史最高 ' + ('%.2f' % ps_hi) + '，現價在歷史區間高端。評等由兩法各半得出，"&IF(' + v("tpcmp") + '<' + v("px") + ',"兩法都低於現價","兩法方向相反，看空全部來自 DCF")&"；DCF 的低值（三情境中 "&COUNTIF(' + "Val!B%d:D%d" % (V["d_ev"], V["d_ev"]) + ',"<0")&" 個情境企業價值為負、加權時下限 0；DCF 目標價 "&' + tx(v("tpdcf"), "0.00") + '&" 美元）反映含股票薪酬的歷史實績下 GAAP 利益率在預測期仍近零或為負，不是規格限制；讀者不應把它當作公司價值就是淨現金。"')
    put("ev", '="2026 Q3 事件（2026-11-05）：實績營收 "&TEXT(h_q326_rev,"#,##0.0")&" 百萬美元（年增 39%），較指引上緣高 "&TEXT(h_q326_rev/g2_rev_q3_hi-1,"0.0%")&"；全年營收指引由 "&TEXT(g2_rev_fy_lo,"#,##0")&"–"&TEXT(g2_rev_fy_hi,"#,##0")&" 上調至 "&TEXT(g3_rev_fy_lo,"#,##0")&"–"&TEXT(g3_rev_fy_hi,"#,##0")&"，12 月 14 日再上調至 "&TEXT(g_rev_lo,"#,##0")&"–"&TEXT(g_rev_hi,"#,##0")&"；模型 FY2026E 營收 "&TEXT(PL!E' + str(R["rev"]) + ',"#,##0")&"（九個月實績加 Q4 指引中點）。2026-05 重組（約 20% 人力）費用九個月 "&TEXT(h_9m26_restr,"0.0")&"，計畫上限 165。"')
    r = put.r + 1
    ws.cell(r, 1, "不適用與未做項目（工作單 G 節）").font = BOLD; r += 1
    for t in ["不適用：Wattonomics 對照與自用算力——理由：Cloudflare 自建網路與 GPU（公司稱 GPU 利用率 70–80%，Interested-party），但資本支出以占營收比輸入，未達 Wattonomics 列名門檻，推論成本以向模型商購買的市場價計（Tokenomics 快照，只讀）。",
              "不適用：Tokenomics 每 MW 持有成本（IF_HoldEcon）群組與 he_all 案——理由：本模型不讀每 MW 成本。",
              "不適用：三層協調（Coord 頁、C0、兩讀數）——理由：非 Siliconomics 覆蓋。",
              "不適用：分部加總（SOTP）——理由：單一應報導分部；Comparable 以核心營收與同業中位 P/S，另加 CPU 運算合約現值。",
              "不適用：收支模組、反向 DCF 之外的融資瀑布——理由：現金與證券 5.1 十億美元、可轉債本金 4.5 十億美元（淨現金 0.6 十億美元為正），公司自由現金流因 CPU 運算合約的設備投資在 FY2026 與 FY2027 為負、FY2028 起轉正；公司稱以現金支應，不需要新債。",
              "未做：先驗（本批工作單 G 節：先驗跳過）。",
              "後續計畫（原訂 v0.2、迄今未做）：改讀 software_ai/unit_economics 的 P、U 原型輸出（本版 In 頁自建，變數名稱一致）；與 unit_economics 的差異：本模型的成本不隨價格侵蝕下降（侵蝕不減成本），推論成本與 AI 增量取相對 FY2026 的差。",
              "公司指標與模型參數的差異：non-GAAP 營業利益、non-GAAP EPS、non-GAAP 稀釋股數與大客戶數為公司自訂口徑（Interested-party）；模型自由現金流為營業現金流 − 購置 − 資本化軟體（公司定義），DCF 另用 FCFF 並把股票薪酬當成本。",
              '="承重 Assumed 與可證偽指標：(1) 用量占比 us 與核心用量基礎成長 gb、代理工作負載乘數（w32）——可證偽：公司揭露 Workers／開發者平台營收或 pay-per-crawl 付費營收；(2) 受保護單位數年增 gu 與代理身分數、加購、侵蝕——可證偽：公司揭露客戶數、單位數或模組採用；(3) 核心營業利益率改善與股票薪酬占營收下降——九個月實績：non-GAAP 營業利益率 "&TEXT(h_9m26_ngebit/h_9m26_rev,"0.0%")&"（Q3 "&TEXT(h_q326_ngebit/h_q326_rev,"0.0%")&"），股票薪酬占營收（調節項口徑，含雇主稅）"&TEXT(h_9m26_sbc/h_9m26_rev,"0.0%")&"；重判條件：下一季股票薪酬占營收（調節項口徑）高於 24%（Sens 區間上緣）或 non-GAAP 營業利益率低於 18%（第四季指引 21.3%）。(4) 承重 Analogy 與 Assumed（G13b；G14 起 sbc_term 與歷史列、明確期預測列同為現金流量表口徑）：延伸期股票薪酬占營收向 sbc_term 收斂（區間 8%–15%，區間依據 2 家同業（Adobe、HubSpot）類比，另有資安對照 2 家（Fortinet、Palo Alto）），使 DCF 目標價由 "&TEXT(' + sx("sbc_conv", "F") + ',"0.00")&"（只加延伸期、不收斂）變 "&TEXT(' + v("tpdcf") + ',"0.00")&"；公司自身 FY2021–FY2025 年度占比沒有下降（只有 9M 對 9M 一個下降讀數）；延伸期 non-GAAP 營業利益率持平在 FY2032 水準、占比下降全數變成 GAAP 利益（sbc_cash＝0）都是 Assumed（改發現金一半時 DCF "&TEXT(' + sx("cash", "F") + ',"0.00")&"）。重判條件：公司連續揭露股票薪酬占營收下降（年度持平，現金流量表口徑約 21%）則收斂有自身證據；non-GAAP 營業利益率若隨占比下降而下降，sbc_cash 取高值。"',
              "市場資料日期：現價 %.2f（%s 收盤）讀自 data/px/closes_%s.csv（Yahoo Finance 日線收盤，未還原股利；單一來源，前一版 2026-11-27 為兩來源）；無風險利率 %.2f%%（%s；%s）；同業 P/S 六家與 Zscaler 對照列的價格日皆為 %s（逾期 0 家；價格取同一收盤檔、股數與 TTM 營收見 data/px/peer_fundamentals_%s.csv，Recon 第 4 節逐家標示）；β 兩來源（StockAnalysis 1.37、Yahoo 1.64；Yahoo 頁面日期未標，頁內報價日為 10 月中、年份未標）未更新；賣方共識與管理層目標（2026-11-09 與投資人日）未更新；RSU、PSU 與選擇權期末數取 10-Q（2026-09-30）Note 9 準備股表與 Note 10（RSU 8.614 扣績效條件 PSU 0.102 與市值條件 PSU 0.350＝8.162；選擇權 4.320 扣績效選擇權約 2.4＝1.920；PSU 與績效選擇權只放 Sens）；選擇權行使價 10-Q 未揭露，沿用 2025-12-31 的 31.56。" % (PXC["close"], PXC["date"], PXD, RFU["value"] * 100, RFU["date"], RFU["tag"], PEER_MAX, PXD),
              "可轉債與未建模事項：2030 年票（本金 2,000，換股價約 247.67）已價內、2031 年票（2,500，約 496.94）價外，以本金計債務、不計換股稀釋（capped call 上限 469.73／854.12 高於現價，抵銷）；營業租賃負債 265.6 不計；2026-10 新簽運算與機房承諾 461.1 未入模型（只在資本支出高案）；Replicate 與 VoidZero 等併購只含於實績，未另行預測。"]:
        ws.cell(r, 1, t); r += 1
    res = {"rga": RW_RC["rga"], "rgb": RW_RC["rgb"], "note": RW_REV["note"], "m1": RW_REV["m1"], "m0": RW_REV["m0"], "evs": RW_REV["evs"], "sbc": RW_REV["sbc"], "rev": RW_RC["rev"], "fyrev": RW_RC["fyrev"], "fyng": RW_RC["fyng"]}
    for rr in range(1, r + 1):
        c = ws.cell(rr, 1)
        if isinstance(c.value, str) and "{" in c.value: c.value = re.sub(r"\{(\w+)\}", lambda m: str(res[m.group(1)]), c.value)
    ws.column_dimensions["A"].width = 160
    ws._rows = rows


def sources(ws):
    ws["A1"] = "Sources — 出處清單（逐列紀錄見 data/facts_cloudflare.csv）"
    r = 3
    for k, v in SRC.items():
        ws.cell(r, 1, k); ws.cell(r, 2, v); r += 1
    for t in ["WebSearch／WebFetch 擷取日 2026-11-29（財報、10-Q、共識；股價與同業 P/S 於 G14 改讀共用資料檔）；RelHist 取自共用庫 relmult_hist/out/cloudflare.json；同業 P/S 與歷史相對值由 rel_target.py 依六家同業重算，現價資料取自共用庫 peer_ps_" + PXD + "_cloudflare.json（" + PEER_MAX + " 價格日）；2026-12-03 查 SEC 申報清單（data.sec.gov/submissions/CIK0001477333.json）：2026-11-05 之後無新的 10-Q／10-K／8-K 財報申報", "software_ai/cloudflare/data/tokenomics_snapshot_v22.6.json（Tokenomics v22.0，commit 79f6b30）"]:
        ws.cell(r, 2, t); r += 1
    ws.column_dimensions["B"].width = 160


# ====================================================================== Excel 相容掃描（G11-8）
CELLLIKE = re.compile(r"^[A-Za-z]{1,3}[0-9]+$"); RCLIKE = re.compile(r"^[RrCc][0-9]+$|^[RrCc]$|^[Rr][0-9]*[Cc][0-9]*$")
def excel_safe(wb, split=True):
    """掃描：定義名稱不得像儲存格位址或 R／C 開頭加數字；公式字串常值超過 255 字元者以 & 分段（每段 ≤250）。回傳掃描結果。"""
    bad_names = [n for n in wb.defined_names if CELLLIKE.match(n) or RCLIKE.match(n)]
    nsplit = 0; maxlit = 0; maxlen = 0; nformula = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not (isinstance(v, str) and v.startswith("=")): continue
                nformula += 1
                out = []; i = 0; changed = False
                while i < len(v):
                    ch = v[i]
                    if ch != '"': out.append(ch); i += 1; continue
                    j = i + 1; buf = []
                    while j < len(v):
                        if v[j] == '"':
                            if j + 1 < len(v) and v[j + 1] == '"': buf.append('""'); j += 2; continue
                            break
                        buf.append(v[j]); j += 1
                    text = "".join(buf)
                    plain = text.replace('""', '"')
                    maxlit = max(maxlit, len(plain))
                    if len(plain) > 255 and split:
                        pieces = []; cur = []; n = 0
                        for tok in buf:
                            w = 1
                            if n + w > 250: pieces.append("".join(cur)); cur = []; n = 0
                            cur.append(tok); n += w
                        pieces.append("".join(cur))
                        out.append("&".join('"' + p + '"' for p in pieces)); changed = True; nsplit += 1
                    else:
                        out.append('"' + text + '"')
                    i = j + 1
                if changed: c.value = "".join(out); v = c.value
                maxlen = max(maxlen, len(v))
    return {"bad_names": bad_names, "n_formulas": nformula, "n_split": nsplit, "max_literal_before_split": maxlit, "max_formula_len": maxlen}


# ====================================================================== 重算與主流程
def recalc(paths, outdir, tag="p0"):
    os.makedirs(outdir, exist_ok=True)
    prof = os.environ.get("LO_PROFILE") or os.path.join(SCR, "lo_profile_" + tag)   # 多代理同時建置時由環境變數指定獨立設定檔
    for i in range(0, len(paths), 20):
        batch = paths[i:i + 20]
        subprocess.run(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outdir] + batch,
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8"), timeout=1800)

def recalc_parallel(paths, outdir, jobs):
    from concurrent.futures import ThreadPoolExecutor
    chunks = [paths[i::jobs] for i in range(jobs)]
    with ThreadPoolExecutor(max_workers=jobs) as ex:
        list(ex.map(lambda a: recalc(a[1], outdir, f"j{a[0]}") if a[1] else None, enumerate(chunks)))

def read_out(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    v = wb["Val"]; lab = {str(v.cell(r, 1).value): r for r in range(1, v.max_row + 1) if v.cell(r, 1).value}
    g = lambda s: v.cell(lab[s], 2).value
    out = {"tp": g("加權目標價（DCF 與 Comparable 加權）"), "dcf": g("DCF 目標價（三情境加權）"), "cmp": g("Comparable 目標價（同業 P/S 法，三情境加權）")}
    evs = []
    for sh in ("PL_A", "PL", "PL_C"):
        w = wb[sh]
        evs.append(next(w.cell(r, 3).value for r in range(1, w.max_row + 1) if w.cell(r, 1).value == "企業價值 EV"))
    out["ev"] = evs
    return out, wb

def input_hash():
    h = hashlib.sha256()
    for it in IN:
        h.update(repr(it).encode("utf-8"))
    h.update(TK["source"]["commit"].encode()); h.update(json.dumps(RELG, sort_keys=True).encode()); h.update(json.dumps(PSG, sort_keys=True).encode())
    return h.hexdigest()[:10]

# v0.5 影響拆解：由 v0.4 的同業法出發，逐步換成本版（每步在前一步上只改一件事）
_ALL6 = lambda v: {f"ps_{k}": v for k, _, _ in CPEERS}
V05_STEPS = [
    ("prev", "前一版 v0.4 的同業法（同一收盤）", "七家中位（含 Zscaler）、過去四季成長比、稀釋股數", dict(_ALL6(PSG_OLD["peer_median_ps"]), rel_adj=RELG_OLD["geo_base"], cmp_sh=1.0)),
    ("peer", "＋移出 Zscaler", "六家中位；歷史相對值以六家重算", {"rel_adj": RELG["today"]["base"], "cmp_sh": 1.0}),
    ("grow", "＋成長比改目標日往前四季", "本公司核心營收對同業中位", {"cmp_sh": 1.0})]

def v05_steps(wd, bid):
    res = {}
    for k, ov in [(k, ov) for k, _, _, ov in V05_STEPS]:
        pth = os.path.join(wd, f"v05_{k}.xlsx"); build(ov=ov, build_id=bid).save(pth)
        recalc([pth], os.path.join(wd, "out"), "v05")
        o, _ = read_out(os.path.join(wd, "out", f"v05_{k}.xlsx")); o["px"] = PXC["close"]; res[k] = o
        print("拆解", k, o)
    return res

def main():
    os.makedirs(SCR, exist_ok=True)
    jobs = int(os.environ.get("JOBS", "2"))
    bid = f"cloudflare-v{VER}-{input_hash()}"
    wd = os.path.join(SCR, "run"); shutil.rmtree(wd, ignore_errors=True); os.makedirs(wd)
    sens_path = os.path.join(HERE, "data", f"sens_v{VER.replace('.', '')}.json")
    base = build(build_id=bid); bp = os.path.join(wd, "base.xlsx"); base.save(bp)
    scan = base._scan
    print("Excel 相容掃描：", json.dumps(scan, ensure_ascii=False))
    cases = make_cases()
    run_sens = os.environ.get("SENS", "0") == "1" or not os.path.exists(sens_path)
    if "--no-sens" in sys.argv: run_sens = False
    recalc([bp], os.path.join(wd, "out"), "base")
    bout, bwb = read_out(os.path.join(wd, "out", "base.xlsx"))
    fp = bwb["Sens"]["D6"].value
    _pl = bwb["PL"]; _rc = next(r for r in range(1, _pl.max_row + 1) if str(_pl.cell(r, 1).value).startswith("核心營收（不含 CPU"))
    _gc = _pl.cell(_rc, 6).value / _pl.cell(_rc, 5).value - 1
    assert abs(_gc - RELG["growth_ratio"]["company_g"]) < 0.002, f"target_growth 檔的 NET 核心成長 {RELG['growth_ratio']['company_g']} 與模型 {_gc:.4f} 不符，請更新 growth_core"
    print("基準：", bout, "fp", fp)
    if run_sens:
        paths = []; idx = []
        for i, (label, key, setting, lo, hi) in enumerate(cases):
            for side, ov in (("low", lo), ("high", hi)):
                if ov:
                    p = os.path.join(wd, f"c{i:03d}_{side}.xlsx"); build(ov=ov, build_id=bid).save(p); paths.append(p); idx.append((i, side, p))
        recalc_parallel(paths, os.path.join(wd, "out"), jobs)
        sens = {"base": bout, "fp": fp, "cases": [dict() for _ in cases]}
        for i, side, p in idx:
            o, _ = read_out(os.path.join(wd, "out", os.path.basename(p))); sens["cases"][i][side] = o
        sens["v05"] = v05_steps(wd, bid)
        json.dump(sens, open(sens_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    elif "--no-sens" in sys.argv:
        sens = None
    else:
        sens = json.load(open(sens_path, encoding="utf-8"))
        fp = sens.get("fp", fp)
    final = build(sens=sens, fp=fp, rec_tp=bout["tp"], build_id=bid)
    fr = os.path.join(wd, OUTNAME); final.save(fr)
    print("最終檔掃描：", json.dumps(final._scan, ensure_ascii=False))
    recalc([fr], os.path.join(wd, "fin"), "fin")
    os.makedirs(os.path.join(HERE, "dist"), exist_ok=True)
    for old in glob.glob(os.path.join(HERE, "dist", "*.xlsx")): os.remove(old)
    shutil.copy(os.path.join(wd, "fin", OUTNAME), os.path.join(HERE, "dist", OUTNAME))
    json.dump({"scan": final._scan}, open(os.path.join(wd, "scan.json"), "w"), ensure_ascii=False)
    print("完成", OUTNAME)

if __name__ == "__main__":
    main()
