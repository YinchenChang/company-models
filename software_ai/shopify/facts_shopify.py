#!/usr/bin/env python3
"""Shopify（NASDAQ／TSX：SHOP）事實總帳：build_shopify.py 匯入本檔的季度序列、分部營收、年度序列與 SINGLE；單獨執行時寫出 data/facts_shopify.csv。
金額百萬美元（US GAAP），會計年度＝曆年（FY2026＝2026-01-01～2026-12-31）。股數百萬股。擷取日 2026-12-21。
原文：SEC EDGAR 8-K 附件 99.1（季度新聞稿，含財務報表與 GMV、MRR）、10-Q（Q3 2026）、10-K（FY2025）、SEC XBRL companyfacts；網址見 SRC。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-12-21"
_DATA = os.path.join(HERE, "..", "data")
ROOT = os.path.dirname(os.path.dirname(HERE))
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
# rf：共用檔 market_params 的 US 值取值日 2026-12-02，與現價日相差超過 2 個交易日（逾期）。本模型改用現價同日的美國財政部 10 年期殖利率（獨立核對建議，2026-12-21）；
# 共用檔未改。現價日換成其他日期時改回共用檔（下一行條件）。
_RF_SHARED = PX.rf("US")
_RF_LOCAL = {"value": 0.0498, "date": "2026-12-18",
             "source": "美國財政部每日公債殖利率曲線 10 年期，2026-12-18 收盤 4.98%（Advisor Perspectives 轉載：https://www.advisorperspectives.com/dshort/updates/2026/12/18/treasury-yields-snapshot-december-18-2026 ，「The yield on the 10-year note finished December 18, 2026 at 4.98%」）",
             "second_source": None, "tag": "Verified",
             "note": "財政部數據經轉載取得，單一來源；共用檔 market_params_20261218.json 的 US 值為 5.08%（2026-12-02，^TNX）。"}
# SHOP 收盤：先讀每週換價檔 data/px/closes_<日>.csv 的 SHOP 列；該檔沒有 SHOP 列時讀本批收盤檔（Yahoo）。兩者都是建置時讀檔、不寫死。
CLOSES_EXTRA = "markets/invest_map/data/closes_extra_20261221_b2.csv"
try:
    _w = PX.close("SHOP")
    PXC = {"close": round(_w["close"], 4), "date": _w["date"], "source": f"software_ai/data/px/closes_{PX.DATE}.csv（{_w['source']}）"}   # 與下方備援同樣取到小數 4 位（2026-12-21 接上每週換價時統一，現價 165.71 逐格不變）
    PXFILE = f"software_ai/data/px/closes_{PX.DATE}.csv"
except KeyError:
    _rows = [r for r in csv.DictReader(open(os.path.join(ROOT, CLOSES_EXTRA), encoding="utf-8-sig")) if r["symbol"] == "SHOP"]
    _last = max(_rows, key=lambda r: r["date"])
    PXC = {"close": round(float(_last["close"]), 4), "date": _last["date"], "source": f"{CLOSES_EXTRA}（Yahoo Finance 日線收盤 SHOP〔NASDAQ，美元〕，未還原股利）"}
    PXFILE = CLOSES_EXTRA
PXDATE = datetime.date.fromisoformat(PXC["date"])
PXRF = _RF_LOCAL if PXC["date"] == _RF_LOCAL["date"] else _RF_SHARED
RF_LOCAL = PXRF is _RF_LOCAL
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, "shopify.json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
_PSF = f"peer_ps_{PX.DATE}_shopify.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"]["shopify"]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"AMZN": ("Amazon（AMZN）", "US GAAP（美元）", "電商平台與第三方賣家服務（Buy with Prime）；代理式購物入口（Rufus、Buy for Me）"),
          "MELI": ("MercadoLibre（MELI）", "US GAAP（美元）", "電商平台＋支付（Mercado Pago）"),
          "SE": ("Sea（SE；Shopee）", "US GAAP（美元）", "電商平台＋支付（Shopee、Monee）"),
          "PYPL": ("PayPal（PYPL）", "US GAAP（美元）", "線上結帳與支付（與 Shop Pay 競爭；代理式結帳）"),
          "XYZ": ("Block（XYZ；Square）", "US GAAP（美元）", "商家商務平台與門市 POS（與 Shopify POS 競爭）")}
_PROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, "shopify.csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"]["shopify"]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _PROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

E = "https://www.sec.gov/Archives/edgar/data/1594805/"
SRC = {
    "Q326": E + "000159480526000067/exhibit991pressreleaseq320.htm", "Q226": E + "000159480526000046/exhibit991pressreleaseq220.htm",
    "Q126": E + "000159480526000018/exhibit991pressreleaseq120.htm", "Q425": E + "000159480526000006/exhibit991pressreleaseq420.htm",
    "Q325": E + "000159480525000088/exhibit991pressreleaseq320.htm", "Q225": E + "000159480525000072/exhibit991pressreleaseq220.htm",
    "Q125": E + "000159480525000045/exhibit991pressreleaseq120.htm", "Q424": E + "000159480525000011/exhibit991pressreleaseq420.htm",
    "10Q326": E + "000159480526000068/shop-20260930.htm", "10K25": E + "000159480526000007/shop-20251231.htm",
    "xbrl": "https://data.sec.gov/api/xbrl/companyfacts/CIK0001594805.json",
    "beta": "https://stockanalysis.com/stocks/shop/statistics/", "beta_yh": "https://finance.yahoo.com/quote/SHOP/key-statistics/",
    "cons": "https://stockanalysis.com/stocks/shop/forecast/",
    "ai_q3": "https://ppc.land/shopify-revenue-gains-32-to-3-7bn-as-ai-referred-orders-rise-3-3x/",
}
QS = ["Q4'24", "Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
QEND = ["2024-12", "2025-03", "2025-06", "2025-09", "2025-12", "2026-03", "2026-06", "2026-09"]
SRC_Q = dict(zip(QS, [SRC[k] for k in ("Q424", "Q125", "Q225", "Q325", "Q425", "Q126", "Q226", "Q326")]))
QDATA = {  # 百萬美元（合併損益表、現金流量表；費用與現金流出寫正值）；GMV 百萬美元；MRR 與放款餘額為期末值
    "rev":   [2812, 2360, 2680, 2844, 3672, 3170, 3583, 3742],
    "rsub":  [666, 620, 656, 699, 777, 750, 802, 836],
    "rmer":  [2146, 1740, 2024, 2145, 2895, 2420, 2781, 2906],
    "csub":  [134, 123, 121, 128, 148, 148, 163, 175],
    "cmer":  [1326, 1068, 1257, 1325, 1831, 1476, 1712, 1786],
    "sm":    [348, 405, 415, 410, 433, 496, 498, 466],
    "td":    [351, 377, 394, 375, 390, 437, 445, 497],
    "ga":    [112, 109, 122, 115, 125, 115, 136, 130],
    "tl":    [76, 75, 80, 148, 114, 116, 141, 120],
    "oi":    [465, 203, 291, 343, 631, 382, 488, 568],
    "intinc": [72, 65, 106, 81, 79, 75, 66, 65],
    "nonop": [956, -973, 788, -35, 261, -1016, 1287, -69],
    "tax":   [128, -88, 173, 44, 149, -53, 273, 37],
    "ni":    [1293, -682, 906, 264, 743, -581, 1502, 462],
    "da":    [8, 8, 8, 8, 7, 7, 7, 7],
    "sbc":   [109, 114, 113, 107, 115, 132, 128, 140],
    "ocf":   [615, 367, 428, 513, 725, 481, 658, 818],
    "capex": [4, 4, 6, 6, 10, 5, 4, 2],
    "buyb":  [0, 0, 0, 0, 0, 491, 1420, 562],
    "gmv":   [94460, 74750, 87837, 92013, 123841, 100743, 115567, 119145],
    "mrr":   [178, 182, 185, 193, 205, 212, 221, 230],
    "loans": [1224, 1392, 1597, 1733, 1784, 2097, 2184, 2350],
}
QLAB = {"rev": "營收", "rsub": "訂閱解決方案營收", "rmer": "商家解決方案營收", "csub": "營收成本：訂閱解決方案", "cmer": "營收成本：商家解決方案",
        "sm": "銷售及行銷費用", "td": "研究及開發費用", "ga": "一般及行政費用", "tl": "交易與放款損失", "oi": "營業利益（US GAAP）",
        "intinc": "利息收入（XBRL InterestIncomeExpenseNonoperatingNet）", "nonop": "營業外淨額（利息收入、股權投資公允價值損益、權益法損益、匯兌；＝稅前 − 營業利益）",
        "tax": "所得稅（負＝利益）", "ni": "淨利", "da": "折舊與攤銷", "sbc": "股份基礎薪酬", "ocf": "營業活動現金流量淨額",
        "capex": "購置物業及設備", "buyb": "買回普通股（現金）", "gmv": "GMV（商品交易總額；公司 KPI）", "mrr": "MRR（月經常性營收，期末；公司 KPI）",
        "loans": "放款與商家預支款淨額（期末；Shopify Capital）"}
QBASIS = {"gmv": "公司 KPI（非 GAAP）：經平台成交的訂單總額，扣退款，含運費、關稅與增值稅", "mrr": "公司 KPI：期末所有訂閱方案月費合計（不含變動平台費）",
          "loans": "資產負債表「Loans and merchant cash advances, net」；2026-04 起商家預支款現金流改列投資活動",
          "nonop": "＝稅前利益 − 營業利益（Derived from XBRL NetIncomeLoss＋IncomeTaxExpenseBenefit）", "intinc": "SEC XBRL"}
YYR = ["FY2023", "FY2024", "FY2025"]
YSRC = [SRC["Q424"], SRC["Q424"], SRC["Q425"]]
YDATA = {
    "y_rev": ("營收", [7060, 8880, 11556]),
    "y_rsub": ("訂閱解決方案營收", [1837, 2350, 2752]),
    "y_rmer": ("商家解決方案營收", [5223, 6530, 8804]),
    "y_csub": ("營收成本：訂閱解決方案", [354, 434, 520]),
    "y_cmer": ("營收成本：商家解決方案", [3191, 3974, 5481]),
    "y_sm": ("銷售及行銷費用", [1220, 1393, 1663]),
    "y_td": ("研究及開發費用", [1730, 1367, 1536]),
    "y_ga": ("一般及行政費用", [491, 410, 471]),
    "y_tl": ("交易與放款損失", [152, 227, 417]),
    "y_ox": ("其他營業費用（FY2023 物流事業出售相關減損與重組 1,340）", [1340, 0, 0]),
    "y_oi": ("營業利益", [-1418, 1075, 1468]),
    "y_nonop": ("營業外淨額（含股權投資公允價值損益）", [1603, 1153, 41]),
    "y_tax": ("所得稅", [53, 209, 278]),
    "y_ni": ("淨利", [132, 2019, 1231]),
    "y_da": ("折舊與攤銷", [70, 36, 31]),
    "y_sbc": ("股份基礎薪酬", [615, 430, 449]),
    "y_ocf": ("營業活動現金流量淨額", [944, 1616, 2033]),
    "y_capex": ("購置物業及設備", [39, 19, 26]),
    "y_gmv": ("GMV（商品交易總額）", [235910, 292275, 378441]),
    "y_mrr": ("MRR（年底）", [144, 178, 205]),
    "y_loans": ("放款與商家預支款淨額（年底）", [816, 1224, 1784]),
}

SQ3 = SRC["10Q326"]
SINGLE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（SHOP 收盤，美元）", PXC["close"], "美元", PXC["date"], "NASDAQ 收盤（Yahoo Finance 日線，未還原股利）", PXC["source"], "Verified", ""),
  "sh_a": ("Class A 次級表決權股（2026-09-30）", 1208.317826, "百萬股", "2026-09-30", "10-Q 資產負債表股本欄：1,208,317,826 股", SQ3, "Verified", ""),
  "sh_b": ("Class B 限制表決權股（2026-09-30）", 78.065084, "百萬股", "2026-09-30", "10-Q 資產負債表：78,065,084 股（另 1 股 Founder Share）", SQ3, "Verified", ""),
  "sh_cover": ("流通股（10-Q 封面 2026-10-30：Class A＋Class B）", 1286.522012, "百萬股", "2026-10-30", "Class A 1,208,456,928＋Class B 78,065,084；只用於同業 P/S 表（與 StockAnalysis 市值口徑一致）", SQ3, "Verified", ""),
  "opt_n": ("流通在外選擇權（2026-09-30）", 11.821761, "百萬股", "2026-09-30", "加權平均履約價 91.80 美元；可行使 5.369 百萬股", SQ3, "Verified", ""),
  "opt_k": ("選擇權加權平均履約價", 91.80, "美元", "2026-09-30", "10-Q 股東權益附註", SQ3, "Verified", ""),
  "rsu_n": ("流通在外限制型股票單位（2026-09-30）", 4.344951, "百萬股", "2026-09-30", "加權授予日公允價值 119.20 美元", SQ3, "Verified", ""),
  "dil_q3": ("稀釋加權股數（Q3 2026）", 1290.726742, "百萬股", "Q3'26", "新聞稿 EPS 表", SRC["Q326"], "Verified", ""),
  "cash": ("現金及約當現金", 1868, "百萬美元", "2026-09-30", "合併資產負債表", SRC["Q326"], "Verified", ""),
  "ms": ("有價證券（流動）", 2859, "百萬美元", "2026-09-30", "同上", SRC["Q326"], "Verified", ""),
  "lti": ("長期投資（長期有價證券）", 524, "百萬美元", "2026-09-30", "同上（XBRL MarketableSecuritiesNoncurrent 524）", SRC["Q326"], "Verified", ""),
  "eqinv": ("股權及其他投資（以公允價值列帳 3,205：Affirm 1,405、Global-E 879、Klaviyo、Flexport 可轉債 351 等；其他 1,706：無易於決定公允價值者，衡量替代法，主要為私募股權）", 4911, "百萬美元", "2026-09-30", "合併資產負債表；10-Q 公允價值附註", SQ3, "Verified", ""),
  "eqm": ("權益法投資（Flexport）", 538, "百萬美元", "2026-09-30", "合併資產負債表", SRC["Q326"], "Verified", ""),
  "debt": ("有息債務（可轉換公司債已於 2025 年 11 月到期清償）", 0, "百萬美元", "2026-09-30", "XBRL ConvertibleDebtCurrent：2025-09-30 920、2025-12-31 0；2026-09-30 資產負債表無借款", SRC["xbrl"], "Verified", ""),
  "pen_q326": ("Shopify Payments 滲透率（Q3 2026）", 0.68, "比例", "Q3'26", "經 Shopify Payments 的 GMV 81.4B ÷ GMV；Q3 2025 為 65%（60.2B）", SQ3, "Verified", ""),
  "buyb_rem": ("剩餘買回授權（2026-09-30）", 2524, "百萬美元", "2026-09-30", "授權合計 50 億美元（2026-02 20 億＋2026-Q2 30 億）；2026 年前三季買回 2,473", SQ3, "Verified", ""),
  "g_q4rev": ("Q4 2026 營收指引：年增「低三十幾 %」", 0.32, "比例", "Q4'26", "Q3 2026 新聞稿 2026 Outlook；本模型以 32% 為中點讀數（對 Q4 2025 3,672＝4,847）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4opx": ("Q4 2026 營業費用占營收指引 29%–30%", 0.295, "比例", "Q4'26", "Q3 2026 新聞稿 2026 Outlook（中點）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4sbc": ("Q4 2026 股份薪酬指引", 155, "百萬美元", "Q4'26", "Q3 2026 新聞稿 2026 Outlook", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4fcfm": ("Q4 2026 自由現金流利益率指引：與 Q4 2025 相當（19.5%）", 0.195, "比例", "Q4'26", "Q4 2025 自由現金流 715 ÷ 營收 3,672", SRC["Q326"], "Interested-party", "公司指引"),
  "ai_orders": ("AI 搜尋帶來的訂單年增 3.3 倍（Q3 2026；公司稱基期小、未揭露金額與占 GMV 比例）", 3.3, "倍", "Q3'26", "法說會；AI 流量 2.6 倍、轉換率高 64%；首度見到使用者透過私人 AI 代理委託購買", SRC["ai_q3"], "Interested-party", "公司說法（媒體整理）"),
  "ai_econ": ("管理層：代理通路成交的商家經濟條件與一般通路「完全相同」", 0, "—", "Q3'26", "財務長法說會回答；未揭露任何與代理業者的分潤", SRC["ai_q3"], "Interested-party", "公司說法"),
  "ai_ucp": ("Google 2026-01-11 發布 Universal Commerce Protocol（Shopify 共同主導）；Google AI Mode／Gemini 2026-09-18 起為 Shopify 商家開原生結帳；Microsoft Copilot 結帳 2026-01；OpenAI 2026-03 終止 ChatGPT Instant Checkout", 0, "—", "2026", "媒體整理（PPC Land）；非公司財報", SRC["ai_q3"], "Interested-party", "媒體轉述"),
  "mkt_q3": ("市場反應：Q3 2026 財報後盤前下跌 6.65%（156.22 → 145.83 美元）", -0.0665, "比例", "2026-11-03", "營收符合預期、調整後 EPS 0.49 對共識 0.47；毛利率 47.6%（上年 48.9%，支付占比上升）", SRC["ai_q3"], "Interested-party", "媒體轉述"),
  "beta_ss": ("β（StockAnalysis，5 年）", 2.68, "倍", "2026-12-20", "統計頁 Beta (5Y)", SRC["beta"], "Verified", ""),
  "beta_yh": ("β（Yahoo Finance，5 年月報酬）", 2.62, "倍", "2026-10-19", "key-statistics 頁 Beta (5Y Monthly)（頁面快照 2026-10-19）", SRC["beta_yh"], "Verified", ""),
  "rf": ("無風險利率（美國 10 年期公債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), (PXRF["source"] if RF_LOCAL else f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）"), PXRF["tag"], ""),
  "cons_tp": ("共識目標價（美元）", 177.29, "美元", "2026-11-13", "StockAnalysis：平均 177.29（中位 180、低 120、高 220；55 位分析師），共識評等 Buy；頁面價格日 2026-11-13（逾期）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev26": ("共識 FY2026 營收", 15310, "百萬美元", "2026-11-05", "StockAnalysis Revenue This Year 15.31B（+32.51%）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev27": ("共識 FY2027 營收", 19360, "百萬美元", "2026-11-05", "StockAnalysis Revenue Next Year 19.36B（+26.40%）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_eps27": ("共識 FY2027 EPS（非 GAAP）", 2.46, "美元", "2026-11-05", "StockAnalysis EPS Next Year 2.46（非 GAAP）", SRC["cons"], "Interested-party", "賣方預估"),
  "pfg_shop": ("前瞻營收年增：Shopify FY2027E（共識）", 0.2640, "比例", "FY2027E", "Revenue Next Year 19.36B（FY2026E 15.31B）；頁面更新 2026-11-05", SRC["cons"], "Interested-party", "賣方預估"),
  "pfg_amzn": ("同業前瞻營收年增：Amazon FY2027E", 0.1584, "比例", "FY2027E", "Revenue Next Year 960.60B（FY2026E 829.22B）；頁面更新 2026-12-14", "https://stockanalysis.com/stocks/amzn/forecast/", "Interested-party", "賣方預估"),
  "pfg_meli": ("同業前瞻營收年增：MercadoLibre FY2027E", 0.2849, "比例", "FY2027E", "Revenue Next Year 53.73B（FY2026E 41.82B）；頁面更新 2026-12-16", "https://stockanalysis.com/stocks/meli/forecast/", "Interested-party", "賣方預估"),
  "pfg_se": ("同業前瞻營收年增：Sea FY2027E", 0.2238, "比例", "FY2027E", "Revenue Next Year 39.12B（FY2026E 31.97B）；頁面更新 2026-12-14", "https://stockanalysis.com/stocks/se/forecast/", "Interested-party", "賣方預估"),
  "pfg_pypl": ("同業前瞻營收年增：PayPal FY2027E", 0.0398, "比例", "FY2027E", "Revenue Next Year 35.91B（FY2026E 34.53B）；頁面更新 2026-11-11", "https://stockanalysis.com/stocks/pypl/forecast/", "Interested-party", "賣方預估"),
  "pfg_xyz": ("同業前瞻營收年增：Block FY2027E", 0.1121, "比例", "FY2027E", "Revenue Next Year 29.01B（FY2026E 26.08B）；頁面更新 2026-10-26", "https://stockanalysis.com/stocks/xyz/forecast/", "Interested-party", "賣方預估"),
}
NOTFOUND = ["代理式購物（AI 代理）成交 GMV 金額與占比（公司只揭露倍數成長）", "代理業者（模型商）對 Shopify 商家的分潤或費率（公司稱經濟條件相同、未揭露）",
            "Shopify Payments 營收金額（只揭露年增金額與滲透率）", "各季活躍商家數", "Sidekick 等內嵌 AI 推論成本金額",
            "Q4 2024、Q4 2025 稀釋加權股數（XBRL 年度減九個月不可用）", "財報後 FY2028 共識（付費頁）"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc=""):
        rows.append([metric, val, unit, period, basis, src, RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            add(QLAB[k], v, "百萬美元", q, QBASIS.get(k, "US GAAP 合併"), "Shopify 季度新聞稿 " + q + "（" + SRC_Q[q] + "）；SEC XBRL", "Verified")
    for k, (lab, vals) in YDATA.items():
        for y, v, u in zip(YYR, vals, YSRC):
            add(lab, v, "百萬美元", y, "US GAAP 合併；GMV、MRR 為公司 KPI", "Shopify 新聞稿年度欄（" + u + "）；10-K FY2025（" + SRC["10K25"] + "）", "Verified")
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_shopify.csv")
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_shopify.csv", len(rows), "列")
