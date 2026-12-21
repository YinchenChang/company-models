#!/usr/bin/env python3
"""Booking Holdings（NASDAQ：BKNG）事實總帳：build_booking.py 匯入本檔的季度序列、營收類別、年度序列與 SINGLE；單獨執行時寫出 data/facts_booking.csv。
金額百萬美元（US GAAP），會計年度＝曆年（FY2026＝2026-01-01～2026-12-31）。股數百萬股，一律為 2026-04-02 一拆二十五後口徑。擷取日 2026-12-21。
原文：SEC EDGAR 8-K 附件 99.1（季度新聞稿，含財務報表）、10-Q（Q1–Q3 2026、Q3 2025）、10-K（FY2025、FY2024）、SEC XBRL companyfacts；網址見 SRC。
間夜數、代理與商家總預訂額取自 10-Q／10-K 管理層討論（Q4＝全年 − 前九個月，Derived 但列 Verified 來源）。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-12-21"
_DATA = os.path.join(HERE, "..", "data")
ROOT = os.path.dirname(os.path.dirname(HERE))
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
# rf：共用檔 market_params 的 US 值取值日 2026-12-02（與現價日相差超過 2 個交易日）。本模型改用現價同日的美國財政部 10 年期殖利率 4.98%（工作單指定）；
# 共用檔未改。現價日換成其他日期時改回共用檔（下一行條件）。
_RF_SHARED = PX.rf("US")
_RF_LOCAL = {"value": 0.0498, "date": "2026-12-18",
             "source": "美國財政部每日公債殖利率曲線 10 年期，2026-12-18 收盤 4.98%（Advisor Perspectives 轉載：https://www.advisorperspectives.com/dshort/updates/2026/12/18/treasury-yields-snapshot-december-18-2026 ）",
             "second_source": None, "tag": "Verified",
             "note": "財政部數據經轉載取得，單一來源；共用檔 market_params_20261218.json 的 US 值為 5.08%（2026-12-02，^TNX）。"}
CLOSES_EXTRA = "markets/invest_map/data/closes_extra_20261221_b2.csv"
try:
    _w = PX.close("BKNG")
    PXC = {"close": round(_w["close"], 4), "date": _w["date"], "source": f"software_ai/data/px/closes_{PX.DATE}.csv（{_w['source']}）"}   # 與下方備援同樣取到小數 4 位（2026-12-21 接上每週換價時統一，現價 153.22 逐格不變）
    PXFILE = f"software_ai/data/px/closes_{PX.DATE}.csv"
except KeyError:
    _rows = [r for r in csv.DictReader(open(os.path.join(ROOT, CLOSES_EXTRA), encoding="utf-8-sig")) if r["symbol"] == "BKNG"]
    _last = max(_rows, key=lambda r: r["date"])
    PXC = {"close": round(float(_last["close"]), 4), "date": _last["date"], "source": f"{CLOSES_EXTRA}（Yahoo Finance 日線收盤 BKNG〔NASDAQ，美元〕，未還原股利）"}
    PXFILE = CLOSES_EXTRA
PXDATE = datetime.date.fromisoformat(PXC["date"])
PXRF = _RF_LOCAL if PXC["date"] == _RF_LOCAL["date"] else _RF_SHARED
RF_LOCAL = PXRF is _RF_LOCAL
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, "booking.json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
_PSF = f"peer_ps_{PX.DATE}_booking.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"]["booking"]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"EXPE": ("Expedia（EXPE）", "US GAAP（美元）", "線上旅行社（Expedia、Hotels.com、Vrbo）＋B2B；Google AI Mode 訂房夥伴"),
          "ABNB": ("Airbnb（ABNB）", "US GAAP（美元）", "民宿與另類住宿平台（Booking.com 另類住宿的主要對手）"),
          "TCOM": ("Trip.com（TCOM；美國 ADS）", "US GAAP（人民幣報表；P/S 以美元市值 ÷ 美元換算營收）", "亞洲線上旅行社（攜程、Trip.com、Skyscanner）")}
_PROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, "booking.csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"]["booking"]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _PROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

E = "https://www.sec.gov/Archives/edgar/data/1075531/"
SRC = {
    "Q326": E + "000107553126000044/q3-26bkngearningsrelease.htm", "Q226": E + "000107553126000036/q2-26bkngearningsrelease.htm",
    "Q126": E + "000107553126000024/q1-26bkngearningsrelease.htm", "Q425": E + "000107553126000008/q4-25bkngearningsrelease.htm",
    "Q325": E + "000107553125000050/q3-25bkngearningsrelease.htm", "Q225": E + "000107553125000035/bkngq22025earningspressr.htm",
    "Q125": E + "000107553125000021/bkngq12025earningspressr.htm", "Q424": E + "000107553125000009/bnkgq42024earningspressr.htm",
    "10Q326": E + "000107553126000045/bkng-20260930.htm", "10Q226": E + "000107553126000037/bkng-20260630.htm", "10Q126": E + "000107553126000025/bkng-20260331.htm",
    "10Q325": E + "000107553125000051/bkng-20250930.htm", "10K25": E + "000107553126000009/bkng-20251231.htm", "10K24": E + "000107553125000010/bkng-20241231.htm",
    "xbrl": "https://data.sec.gov/api/xbrl/companyfacts/CIK0001075531.json",
    "beta": "https://stockanalysis.com/stocks/bkng/statistics/", "beta_yh": "https://finance.yahoo.com/quote/BKNG/key-statistics/",
    "cons": "https://stockanalysis.com/stocks/bkng/forecast/",
    "ai_q3": "https://www.phocuswire.com/news/finance/booking-holdings-q3-2026-earnings",
    "ai_g": "https://skift.com/2026/08/27/googles-agentic-hotel-booking-tool-comes-to-ai-mode/",
}
QS = ["Q4'24", "Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
QEND = ["2024-12", "2025-03", "2025-06", "2025-09", "2025-12", "2026-03", "2026-06", "2026-09"]
SRC_Q = {"Q4'24": SRC["Q425"], "Q1'25": SRC["Q126"], "Q2'25": SRC["Q226"], "Q3'25": SRC["Q326"], "Q4'25": SRC["Q425"], "Q1'26": SRC["Q126"], "Q2'26": SRC["Q226"], "Q3'26": SRC["Q326"]}
QDATA = {  # 百萬美元（損益表取各季新聞稿三個月欄；前一年同季取當年新聞稿的上年欄）；間夜數百萬；費用與現金流出寫正值
    "rn":    [261, 319, 309, 323, 285, 338, 325, 345],   # Q4'25＝公司公布 285（Verified；全年 1,235 減前三季得 284，差 1 為取整，不用相減值）
    "gbm":   [24230, 31170, 32305, 35737, 30814, 38736, 36996, 40712],
    "gba":   [12938, 15500, 14432, 13932, 12219, 15022, 13961, 13749],
    "rmer":  [3336, 2918, 4457, 6131, 4249, 3698, 5127, 6998],
    "ragc":  [1864, 1564, 2044, 2569, 1791, 1528, 1903, 2463],
    "radv":  [271, 280, 297, 308, 309, 306, 322, 332],
    "rftc":  [0, 0, 0, 0, 0, 0, 0, -900],
    "rev":   [5471, 4762, 6798, 9008, 6349, 5532, 7352, 8893],
    "mkt":   [1578, 1777, 2139, 2340, 1930, 2068, 2371, 2588],
    "so":    [750, 702, 899, 1022, 830, 804, 942, 1097],
    "pers":  [853, 693, 896, 945, 869, 893, 900, 944],
    "ga":    [163, 142, 199, 254, 262, 100, 217, 338],
    "it":    [207, 200, 219, 242, 247, 240, 263, 302],
    "da":    [157, 154, 158, 160, 151, 131, 129, 183],
    "imp":   [0, 0, 0, 457, 0, 0, 0, 0],
    "trf":   [34, 32, 38, 105, 30, 25, 30, 23],
    "oi":    [1729, 1062, 2250, 3483, 2030, 1271, 2500, 3418],
    "intexp": [507, 649, 418, 301, 249, 253, 300, 311],
    "intinc": [251, 241, 234, 248, 198, 187, 201, 221],
    "oth":   [91, -258, -962, 39, -116, 194, 159, 95],
    "tax":   [496, 63, 209, 721, 435, 316, 610, 706],
    "ni":    [1068, 333, 895, 2748, 1428, 1083, 1950, 2717],
    "sbc":   [167, 142, 154, 150, 167, 141, 140, 145],
    "ocf":   [721, 3283, 3201, 1435, 1490, 3215, 3719, 1137],
    "capex": [76, 121, 64, 64, 73, 107, 76, 68],
    "buyb":  [1227, 2170, 1498, 653, 2119, 3770, 3988, 2142],
    "div":   [289, 319, 312, 310, 307, 343, 321, 314],
}
QLAB = {"rn": "間夜數（百萬）", "gbm": "商家總預訂額（merchant gross bookings）", "gba": "代理總預訂額（agency gross bookings）",
        "rmer": "商家營收（merchant revenues）", "ragc": "代理營收（agency revenues）", "radv": "廣告及其他營收", "rftc": "FTC 案營收減項（一次性；Q3 2026）",
        "rev": "營收合計", "mkt": "行銷費用", "so": "銷售及其他費用（支付處理、客服等交易成本）", "pers": "人事費用（含股份薪酬）", "ga": "一般及行政費用",
        "it": "資訊科技費用", "da": "折舊與攤銷", "imp": "減損（KAYAK 商譽與無形資產，Q3 2025）", "trf": "轉型計畫成本",
        "oi": "營業利益（US GAAP）", "intexp": "利息費用", "intinc": "利息及股利收入", "oth": "其他收入（費用）淨額（歐元債匯兌、股權投資損益等）",
        "tax": "所得稅", "ni": "淨利", "sbc": "股份基礎薪酬", "ocf": "營業活動現金流量淨額", "capex": "購置物業及設備", "buyb": "買回普通股（現金）", "div": "支付股利（現金）"}
QBASIS = {"rn": "10-Q／10-K 管理層討論；Q4＝全年 − 前九個月（Derived）", "gbm": "10-Q／10-K 管理層討論；Q4＝全年 − 前九個月（Derived）；公司營運統計（非 GAAP）",
          "gba": "同上", "ocf": "現金流量表為累計數；單季＝累計差（Derived）", "capex": "同上", "buyb": "同上", "div": "同上",
          "rftc": "Q3 2026 新聞稿與 10-Q 附註 13：Priceline 的 FTC 案營收減項 900（另 G&A 認列損失 100）"}
YYR = ["FY2023", "FY2024", "FY2025"]
YSRC = [SRC["10K25"], SRC["10K25"], SRC["10K25"]]
YDATA = {
    "y_rn": ("間夜數（百萬）", [1049, 1144, 1235]),
    "y_gbm": ("商家總預訂額", [81721, 104182, 130025]),
    "y_gba": ("代理總預訂額", [68906, 61398, 56082]),
    "y_rmer": ("商家營收", [10936, 14142, 17755]),
    "y_ragc": ("代理營收", [9414, 8524, 7968]),
    "y_radv": ("廣告及其他營收", [1015, 1073, 1194]),
    "y_rev": ("營收合計", [21365, 23739, 26917]),
    "y_mkt": ("行銷費用", [6773, 7278, 8186]),
    "y_so": ("銷售及其他費用", [2744, 3120, 3453]),
    "y_pers": ("人事費用（含股份薪酬）", [3294, 3354, 3403]),
    "y_ga": ("一般及行政費用", [1560, 1036, 857]),
    "y_it": ("資訊科技費用", [655, 771, 908]),
    "y_da": ("折舊與攤銷", [504, 591, 623]),
    "y_imp": ("減損與轉型計畫成本", [0, 34, 662]),
    "y_oi": ("營業利益", [5835, 7555, 8825]),
    "y_intexp": ("利息費用", [897, 1295, 1617]),
    "y_intinc": ("利息及股利收入", [1020, 1114, 921]),
    "y_oth": ("其他收入（費用）淨額", [-477, -82, -1297]),
    "y_tax": ("所得稅", [1192, 1410, 1428]),
    "y_ni": ("淨利", [4289, 5882, 5404]),
    "y_sbc": ("股份基礎薪酬", [530, 599, 613]),
    "y_ocf": ("營業活動現金流量淨額", [7344, 8323, 9409]),
    "y_capex": ("購置物業及設備", [345, 429, 322]),
    "y_buyb": ("買回普通股（現金）", [10377, 6509, 6440]),
    "y_div": ("支付股利（現金）", [0, 1174, 1248]),
}

SQ3 = SRC["10Q326"]
SINGLE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（BKNG 收盤，美元）", PXC["close"], "美元", PXC["date"], "NASDAQ 收盤（Yahoo Finance 日線，未還原股利；2026-04-02 一拆二十五後）", PXC["source"], "Verified", ""),
  "sh_out": ("流通股（2026-09-30：發行 1,618 − 庫藏 872）", 746, "百萬股", "2026-09-30", "10-Q 資產負債表與 XBRL CommonStockSharesIssued、TreasuryStockCommonShares（百萬股取整）", SQ3, "Verified", ""),
  "sh_cover": ("流通股（10-Q 封面 2026-10-26）", 743.701257, "百萬股", "2026-10-26", "743,701,257 股；只用於同業 P/S 表（與 StockAnalysis 市值口徑一致）", SQ3, "Verified", ""),
  "rsu_n": ("未既得限制型股票單位（2026-09-30）", 5.388, "百萬股", "2026-09-30", "10-Q 股份薪酬附註：5,388 千股（加權授予日公允價值 171.47 美元）", SQ3, "Verified", ""),
  "psu_n": ("未既得績效股票單位（2026-09-30）", 2.445, "百萬股", "2026-09-30", "10-Q 股份薪酬附註：2,445 千股", SQ3, "Verified", ""),
  "opt_n": ("流通在外員工選擇權（2025-12-31；拆股後）", 0.12895, "百萬股", "2025-12-31", "10-K FY2025：5,158 股（拆股前）x 25；全部可行使", SRC["10K25"], "Verified", ""),
  "opt_k": ("選擇權加權平均履約價（拆股後）", 56.44, "美元", "2025-12-31", "10-K FY2025：1,411 美元（拆股前）÷ 25", SRC["10K25"], "Verified", ""),
  "dil_q3": ("稀釋加權股數（Q3 2026）", 753, "百萬股", "Q3'26", "新聞稿 EPS 表", SRC["Q326"], "Verified", ""),
  "cash": ("現金及約當現金", 15814, "百萬美元", "2026-09-30", "合併資產負債表（另有受限現金，合計 16,044）", SRC["Q326"], "Verified", ""),
  "lti": ("長期投資（上市股權 278＋私募股權 157）", 435, "百萬美元", "2026-09-30", "合併資產負債表；10-Q 投資附註", SQ3, "Verified", ""),
  "debt_st": ("短期債務", 1987, "百萬美元", "2026-09-30", "合併資產負債表（帳面值）", SRC["Q326"], "Verified", ""),
  "debt_lt": ("長期債務", 18074, "百萬美元", "2026-09-30", "合併資產負債表（帳面值；多為歐元債）；2026-11-13 另發新債（8-K），現金與債務同增，期後不調整", SRC["Q326"], "Verified", ""),
  "ftc_liab": ("FTC 案應計負債（營收減項 900＋一般及行政 100）", 1000, "百萬美元", "2026-09-30", "10-Q 附註 13：列於應計費用及其他流動負債；和解未定，FTC 可能求償更多", SQ3, "Verified", ""),
  "esp_liab": ("西班牙競爭主管機關（CNMC）罰款應計負債", 469, "百萬美元", "2026-09-30", "10-Q 附註 13：列於其他長期負債；上訴中、繳納暫停", SQ3, "Verified", ""),
  "dps_q4": ("第四季已宣告每股股利（2026-12-11 登記、2026-12-31 支付）", 0.42, "美元", "2026-11-03", "Q3 2026 新聞稿：董事會宣告；評價日（2026-09-30）資產負債表未列，現價日已除息", SRC["Q326"], "Verified", ""),
  "dps_q": ("每季股利（2026 年各季）", 0.42, "美元", "2026", "XBRL CommonStockDividendsPerShareDeclared：Q1–Q3 2026 各 0.42（拆股後）", SRC["xbrl"], "Verified", ""),
  "buyb_rem": ("剩餘買回授權（2026-09-30）", 12400, "百萬美元", "2026-09-30", "Q3 2026 新聞稿；前三季買回 9,900", SRC["Q326"], "Verified", ""),
  "direct": ("近四季間夜經直接通路的比例：五成五左右（mid-fifties），與上年相近", 0.55, "比例", "Q3'26", "新聞稿 Marketing Metrics；2025 年各季為「mid-fifties 且年增」，2026 年 Q1 起改為「與上年相近」", SRC["Q326"], "Interested-party", "公司說法（區間描述）"),
  "mkt_gb": ("行銷費用占總預訂額 Q3 2026 4.8%（上年 4.7%）：聯盟行銷成長較快、SEO 下降", 0.048, "比例", "Q3'26", "10-Q 管理層討論：「declines in SEO, which remains a small component of our overall distribution mix」", SQ3, "Verified", ""),
  "g_q4rn": ("Q4 2026 間夜數年增指引 1%–3%", 0.02, "比例", "Q4'26", "Q3 2026 新聞稿 Outlook（中點）；假設中東衝突的直接與間接影響持續到年底", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4gb": ("Q4 2026 總預訂額年增指引 2%–4%", 0.03, "比例", "Q4'26", "同上（中點）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4rev": ("Q4 2026 調整後營收年增指引 0%–2%（匯率約 −2%）", 0.01, "比例", "Q4'26", "同上（中點）；調整後營收＝GAAP 營收加回 FTC 減項，Q4 無此項", SRC["Q326"], "Interested-party", "公司指引"),
  "ai_llm": ("大型語言模型轉介的間夜「遠低於」Booking.com 間夜的 1%（Q3 2026 法說）", 0.01, "比例", "Q3'26", "PhocusWire 2026-11-03 整理法說：近幾週加速、ChatGPT 新模型後自然轉介增加；與 OpenAI 合作的付費轉介也在成長", SRC["ai_q3"], "Interested-party", "公司說法（媒體整理）"),
  "ai_conv": ("Priceline 與 Agoda 的 AI 助理使用者轉換率約為非使用者兩倍", 2, "倍", "Q3'26", "財務長法說；未揭露使用者占比與基礎轉換率", SRC["ai_q3"], "Interested-party", "公司說法（媒體整理）"),
  "ai_google": ("Google AI Mode 2026-08-27 起在美國提供對話內訂房：Booking.com、Priceline、Expedia、Trip.com 與 Marriott、Hilton、IHG 等連鎖並列夥伴；飯店或 OTA 為交易方（merchant of record），Google Pay 付款", 0, "—", "2026-08-27", "Skift 報導；是否向夥伴收費未揭露", SRC["ai_g"], "Interested-party", "媒體轉述"),
  "beta_ss": ("β（StockAnalysis，5 年）", 1.14, "倍", "2026-12-12", "統計頁 Beta (5Y)（頁面快照 2026-12-12）", SRC["beta"], "Verified", ""),
  "beta_yh": ("β（Yahoo Finance，5 年月報酬）", 1.13, "倍", "2026-10-20", "key-statistics 頁 Beta (5Y Monthly)（頁面快照 2026-10-20）", SRC["beta_yh"], "Verified", ""),
  "rf": ("無風險利率（美國 10 年期公債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), (PXRF["source"] if RF_LOCAL else f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）"), PXRF["tag"], ""),
  "cons_tp": ("共識目標價（美元）", 215.53, "美元", "2026-11-13", "StockAnalysis：平均 215.53（中位 213、低 150、高 267；36 位分析師），共識評等 Buy；頁面價格日 2026-11-13（逾期）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev26": ("共識 FY2026 營收", 28500, "百萬美元", "2026-11-13", "StockAnalysis Revenue This Year 28.50B（+5.86%；口徑未註明是否含 FTC 減項）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev27": ("共識 FY2027 營收", 31500, "百萬美元", "2026-11-13", "StockAnalysis Revenue Next Year 31.50B（+10.56%）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_eps27": ("共識 FY2027 EPS（非 GAAP）", 12.23, "美元", "2026-11-13", "StockAnalysis EPS Next Year 12.23（非 GAAP；FY2026 10.42）", SRC["cons"], "Interested-party", "賣方預估"),
  "pfg_bkng": ("前瞻營收年增：Booking FY2027E（共識）", 0.1056, "比例", "FY2027E", "Revenue Next Year 31.50B（FY2026E 28.50B，含 FTC 減項的低基期）；頁面更新 2026-11-13", SRC["cons"], "Interested-party", "賣方預估"),
  "pfg_expe": ("同業前瞻營收年增：Expedia FY2027E", 0.0701, "比例", "FY2027E", "Revenue Next Year 17.35B（FY2026E 16.21B）；頁面更新 2026-10-20", "https://stockanalysis.com/stocks/expe/forecast/", "Interested-party", "賣方預估"),
  "pfg_abnb": ("同業前瞻營收年增：Airbnb FY2027E", 0.1157, "比例", "FY2027E", "Revenue Next Year 15.82B（FY2026E 14.18B）；頁面更新 2026-10-23", "https://stockanalysis.com/stocks/abnb/forecast/", "Interested-party", "賣方預估"),
  "pfg_tcom": ("同業前瞻營收年增：Trip.com FY2027E（人民幣）", 0.0905, "比例", "FY2027E", "Revenue Next Year 72.62B 人民幣（FY2026E 66.59B）；預估資料 2026-09-17", "https://stockanalysis.com/stocks/tcom/forecast/", "Interested-party", "賣方預估"),
}
NOTFOUND = ["AI 代理（ChatGPT、Gemini、Google AI Mode 等）成交的間夜數與總預訂額占比（公司只說「遠低於 1%」）", "Google、OpenAI 向 Booking 收取的代理通路費率或分潤",
            "平均每日房價（ADR）的金額（公司只揭露年增百分比）；本模型以「每間夜總預訂額」代替（含機票、租車）", "直接通路比例的精確數字（公司只說五成五左右）",
            "分品牌（Booking.com、Priceline、Agoda、KAYAK、OpenTable）營收", "財報後 FY2028 共識（付費頁）", "第二個股價來源"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc=""):
        rows.append([metric, val, unit, period, basis, src, RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            add(QLAB[k], v, "百萬間夜" if k == "rn" else "百萬美元", q, ("Q4 2025 新聞稿公布值 285（Verified）；全年 1,235 − 前九個月得 284，差 1 為取整，不用相減值" if (k, q) == ("rn", "Q4'25") else QBASIS.get(k, "US GAAP 合併；季度新聞稿三個月欄")), "Booking 季度新聞稿（" + SRC_Q[q] + "）；10-Q／10-K（SEC）", "Verified")
    for k, (lab, vals) in YDATA.items():
        for y, v, u in zip(YYR, vals, YSRC):
            add(lab, v, "百萬間夜" if k == "y_rn" else "百萬美元", y, "US GAAP 合併；間夜與總預訂額為公司營運統計", "10-K FY2025（" + u + "）；FY2023 總預訂額與間夜取 10-K FY2024 與 Q4 2024 新聞稿", "Verified")
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_booking.csv")
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_booking.csv", len(rows), "列")
