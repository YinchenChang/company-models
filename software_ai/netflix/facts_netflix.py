#!/usr/bin/env python3
"""Netflix（NASDAQ NFLX）事實總帳：build_netflix.py 匯入本檔的季度序列、地區營收、年度序列與 SINGLE；單獨執行時寫出 data/facts_netflix.csv。
金額百萬美元（US GAAP），會計年度＝曆年（FY2026＝2026-01-01～2026-12-31）。股數百萬股（已按 2025-11-14 一拆十調整）。擷取日 2026-12-21。
原文：SEC EDGAR 8-K 附件 99.1（股東信，含財務報表）、10-Q、10-K、8-K（Item 1.02），網址見 SRC。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-12-21"
_DATA = os.path.join(HERE, "..", "data")
ROOT = os.path.dirname(os.path.dirname(HERE))
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXRF = PX.rf("US")
# NFLX 收盤：讀每週換價檔 data/px/closes_<日>.csv 的 NFLX 列（2026-12-21 接上每週換價）；該檔沒有 NFLX 列時才讀本批收盤檔（Yahoo）。兩者都是建置時讀檔、不寫死。
CLOSES_EXTRA = "markets/invest_map/data/closes_extra_20261221_b2.csv"
try:
    _w = PX.close("NFLX")
    PXC = {"close": _w["close"], "date": _w["date"], "source": f"software_ai/data/px/closes_{PX.DATE}.csv（{_w['source']}）"}
    PXFILE = f"software_ai/data/px/closes_{PX.DATE}.csv"
except KeyError:
    _rows = [r for r in csv.DictReader(open(os.path.join(ROOT, CLOSES_EXTRA), encoding="utf-8-sig")) if r["symbol"] == "NFLX"]
    _last = max(_rows, key=lambda r: r["date"])
    PXC = {"close": round(float(_last["close"]), 4), "date": _last["date"], "source": f"{CLOSES_EXTRA}（Yahoo Finance 日線收盤 NFLX，未還原股利）"}
    PXFILE = CLOSES_EXTRA
PXDATE = datetime.date.fromisoformat(PXC["date"])
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, "netflix.json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
_PSF = f"peer_ps_{PX.DATE}_netflix.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"]["netflix"]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"DIS": ("Disney（DIS）", "US GAAP（美元；會計年度 10 月制）", "串流與影視內容"), "SPOT": ("Spotify（SPOT）", "IFRS（報表歐元，資料商換美元）", "訂閱制媒體（音訊）＋廣告"),
          "GOOGL": ("Alphabet（GOOGL；YouTube）", "US GAAP（美元）", "注意力與影音廣告（YouTube）"), "META": ("Meta（META）", "US GAAP（美元）", "注意力與短影音廣告"),
          "TTWO": ("Take-Two（TTWO）", "US GAAP（美元；會計年度 3 月制）", "娛樂 IP（遊戲）")}
_PROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, "netflix.csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"]["netflix"]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _PROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

E = "https://www.sec.gov/Archives/edgar/data/1065280/"
SRC = {
    "Q326": E + "000106528026000290/ex991_q326.htm", "Q226": E + "000106528026000211/ex991_q226.htm", "Q126": E + "000106528026000137/ex991_q126.htm",
    "Q425": E + "000106528026000033/ex991_q425.htm", "Q424": E + "000106528025000033/ex991_q424.htm",
    "10Q326": E + "000106528026000291/nflx-20260930.htm", "10K25": E + "000106528026000034/nflx-20251231.htm", "term": E + "000119312526082247/d120618d8k.htm",
    "beta": "https://stockanalysis.com/stocks/nflx/statistics/", "cons": "https://stockanalysis.com/stocks/nflx/forecast/",
    "news_jul": "https://www.bnnbloomberg.ca/business/2026/07/17/netflix-tumbles-as-slowing-growth-less-viewership-data-spook-investors/",
    "news_oct": "https://bdnews24.com/entertainment/rrp6o0aoh4",
}
# 季度：Q4'24～Q3'26；各季取該季或下一季股東信的三個月欄（Q4'24 取 Q4'25 信的前一年同季欄，Q1'25 取 Q1'26 信，以此類推）
QS = ["Q4'24", "Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
QEND = ["2024-12", "2025-03", "2025-06", "2025-09", "2025-12", "2026-03", "2026-06", "2026-09"]
SRC_Q = {"Q4'24": SRC["Q425"], "Q1'25": SRC["Q126"], "Q2'25": SRC["Q226"], "Q3'25": SRC["Q326"], "Q4'25": SRC["Q425"], "Q1'26": SRC["Q126"], "Q2'26": SRC["Q226"], "Q3'26": SRC["Q326"]}
QDATA = {  # 百萬美元（合併損益表、現金流量表；費用與現金流出寫正值）
    "rev":   [10246.513, 10542.801, 11079.166, 11510.307, 12050.762, 12249.757, 12559.938, 12874.176],
    "cor":   [5767.364, 5263.147, 5325.311, 6164.25, 6522.621, 5888.238, 6036.965, 6079.016],
    "amort": [4161.501, 3823.112, 3832.074, 4002.744, 4764.236, 4217.9, 4311.309, 4235.454],
    "sm":    [976.204, 688.37, 713.265, 786.295, 1113.376, 842.217, 823.838, 837.051],
    "td":    [776.505, 822.823, 824.683, 853.584, 890.3, 959.696, 1007.675, 1033.142],
    "ga":    [453.674, 421.462, 441.213, 457.931, 567.802, 602.609, 498.85, 466.367],
    "oi":    [2272.766, 3346.999, 3774.694, 3248.247, 2956.663, 3956.997, 4192.61, 4458.6],
    "intexp": [192.603, 184.172, 182.649, 175.294, 234.395, 262.077, 175.685, 184.701],
    "othinc": [54.105, 50.899, 39.63, 36.457, 45.473, 2852.166, 51.661, 43.006],
    "pbt":   [2134.268, 3213.726, 3631.675, 3109.41, 2767.741, 6547.086, 4068.586, 4316.905],
    "tax":   [265.661, 323.375, 506.262, 562.494, 349.22, 1264.295, 667.172, 652.978],
    "ni":    [1868.607, 2890.351, 3125.413, 2546.916, 2418.521, 5282.791, 3401.414, 3663.927],
    "addc":  [4429.402, 3549.657, 3835.813, 4653.935, 5057.212, 4846.917, 4927.523, 5159.79],
    "dcl":   [-139.537, -411.253, -214.052, 24.262, -9.795, 45.216, -181.794, 93.508],
    "da":    [79.539, 80.067, 80.013, 87.326, 85.983, 98.575, 100.53, 107.1],
    "sbc":   [61.827, 71.977, 80.862, 80.986, 134.624, 140.405, 131.312, 133.723],
    "ocf":   [1536.894, 2789.199, 2423.258, 2825.174, 2111.642, 5290.205, 1743.812, 3162.279],
    "capex": [158.674, 128.277, 155.889, 164.719, 239.335, 196.13, 218.644, 278.766],
    "buyb":  [963.748, 3536.396, 1654.327, 1856.885, 2079.559, 1270.588, 4714.403, 4796.725],
    "dil":   [4378, 4370, 4349, 4340, 4317, 4298, 4261, 4195],
}
QLAB = {"rev": "營收", "cor": "營收成本（含內容攤銷）", "amort": "內容資產攤銷（現金流量表調節項）", "sm": "銷售及行銷費用", "td": "技術及開發費用", "ga": "一般及行政費用",
        "oi": "營業利益（US GAAP）", "intexp": "利息費用", "othinc": "利息及其他收入（Q1'26 含華納兄弟交易終止費 2,800）", "pbt": "稅前利益", "tax": "所得稅", "ni": "淨利",
        "addc": "內容資產增加（現金流量表，正值＝流出）", "dcl": "內容負債變動（現金流量表；正值＝負債增加、減少現金流出）", "da": "物業、設備與無形資產折舊攤銷（非內容）",
        "sbc": "股份基礎薪酬", "ocf": "營業活動現金流量淨額", "capex": "購置物業及設備", "buyb": "買回普通股（現金）", "dil": "完全稀釋加權股數（百萬股，股東信摘要表）"}
QBASIS = {"amort": "現金流量表調節項；內容攤銷列於營收成本內", "addc": "內容現金支出＝內容資產增加 − 內容負債變動（Derived，本頁 Q 頁）", "dil": "股東信摘要表 Shares (FD)；一拆十後"}

# 地區營收（百萬美元；股東信 F/X 中性營收調節表「As Reported」欄，含廣告與避險損益）
RQS = ["Q1'24", "Q2'24", "Q3'24", "Q4'24", "Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
REG = {
    "ucan": [4224.315, 4295.56, 4322.476, 4517.018, 4617.098, 4929.003, 5071.781, 5339.27, 5245.298, 5431.667, 5628.215],
    "emea": [2958.193, 3007.772, 3133.466, 3287.604, 3404.676, 3538.175, 3699.052, 3872.743, 3998.419, 4033.515, 4106.572],
    "latam": [1165.008, 1204.145, 1240.892, 1229.771, 1261.934, 1306.735, 1370.913, 1417.939, 1497.058, 1584.29, 1602.603],
    "apac": [1022.924, 1051.833, 1127.869, 1212.12, 1259.093, 1305.253, 1368.561, 1420.81, 1508.982, 1510.466, 1536.786],
}
REGLAB = {"ucan": "美國與加拿大（UCAN）", "emea": "歐洲、中東與非洲（EMEA）", "latam": "拉丁美洲（LATAM）", "apac": "亞太（APAC）"}
REG_SRC = {q: (SRC["Q425"] if q in ("Q1'24", "Q2'24", "Q4'24") else SRC["Q326"]) for q in RQS}
# 付費會員（百萬；期末；公司 2025 年起停止揭露）與 ARM（美元／月）
MEM = {"ucan": (80.13, 89.63, 17.26), "emea": (88.81, 101.13, 11.11), "latam": (46.00, 53.33, 8.00), "apac": (45.34, 57.54, 7.34)}   # (2023-12, 2024-12, Q4'24 ARM)

YYR = ["FY2023", "FY2024", "FY2025"]
YSRC = [SRC["Q424"], SRC["Q425"], SRC["Q425"]]
YDATA = {
    "y_rev": ("營收", [33723.297, 39000.966, 45183.036]),
    "y_cor": ("營收成本（含內容攤銷）", [19715.368, 21038.464, 23275.329]),
    "y_amort": ("內容資產攤銷", [14197.437, 15301.517, 16422.166]),
    "y_sm": ("銷售及行銷費用", [2657.883, 2917.554, 3301.306]),
    "y_td": ("技術及開發費用", [2675.758, 2925.295, 3391.39]),
    "y_ga": ("一般及行政費用", [1720.285, 1702.039, 1888.408]),
    "y_oi": ("營業利益", [6954.003, 10417.614, 13326.603]),
    "y_int": ("利息費用", [699.826, 718.733, 776.51]),
    "y_oth": ("利息及其他收入", [-48.772, 266.776, 172.459]),
    "y_pbt": ("稅前利益", [6205.405, 9965.657, 12722.552]),
    "y_tax": ("所得稅", [797.415, 1254.026, 1741.351]),
    "y_ni": ("淨利", [5407.99, 8711.631, 10981.201]),
    "y_addc": ("內容資產增加（正值＝流出）", [12554.703, 16223.617, 17096.617]),
    "y_dcl": ("內容負債變動（正值＝負債增加）", [-585.602, -779.135, -610.838]),
    "y_da": ("物業、設備與無形資產折舊攤銷（非內容）", [356.947, 328.914, 333.389]),
    "y_sbc": ("股份基礎薪酬", [339.368, 272.588, 368.449]),
    "y_ocf": ("營業活動現金流量淨額", [7274.301, 7361.364, 10149.273]),
    "y_capex": ("購置物業及設備", [348.552, 439.538, 688.22]),
}

SQ3 = SRC["10Q326"]
SINGLE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（NFLX 收盤，美元）", PXC["close"], "美元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）；一拆十後", PXC["source"], "Verified", ""),
  "sh_out": ("流通股數（2026-09-30）", 4106.325903, "百萬股", "2026-09-30", "10-Q 封面：4,106,325,903 股", SQ3, "Verified", ""),
  "opt_n": ("流通在外選擇權（2026-09-30）", 120.175117, "百萬股", "2026-09-30", "加權平均履約價 41.24 美元；2025-12-31 為 127.68 百萬、36.07 美元", SQ3, "Verified", ""),
  "opt_k": ("選擇權加權平均履約價", 41.24, "美元", "2026-09-30", "10-Q 股東權益附註", SQ3, "Verified", ""),
  "rsu_n": ("流通在外限制型股票單位（2026-09-30）", 1.867761, "百萬股", "2026-09-30", "加權授予日公允價值 98.66 美元", SQ3, "Verified", ""),
  "cash": ("現金及約當現金", 8194.275, "百萬美元", "2026-09-30", "合併資產負債表", SRC["Q326"], "Verified", ""),
  "sti": ("短期投資", 28.678, "百萬美元", "2026-09-30", "同上", SRC["Q326"], "Verified", ""),
  "debt_st": ("短期債務（帳面）", 2474.796, "百萬美元", "2026-09-30", "同上；Q4 有 1,000 到期（已由 2026-07 發債預籌）", SRC["Q326"], "Verified", ""),
  "debt_lt": ("長期債務（帳面）", 12657.598, "百萬美元", "2026-09-30", "同上", SRC["Q326"], "Verified", ""),
  "debt_adj": ("債務發行成本與折價＋公允價值避險調整", 204.409, "百萬美元", "2026-09-30", "非 GAAP 淨債務調節：59.251＋145.158；加回後＝本金口徑（公司稱總債務 15.3B）", SRC["Q326"], "Verified", ""),
  "content_ob": ("串流內容承諾合計（含表外）", 25222.8, "百萬美元", "2026-09-30", "其中表內內容負債 5,608.1；表外部分屬未來營運支出，已在 FCFF 的內容現金支出內，不另扣", SRC["Q326"], "Verified", ""),
  "content_asset": ("內容資產淨額", 34605.477, "百萬美元", "2026-09-30", "合併資產負債表", SRC["Q326"], "Verified", ""),
  "def_rev": ("遞延營收", 1779.633, "百萬美元", "2026-09-30", "同上", SRC["Q326"], "Verified", ""),
  "term_fee": ("華納兄弟交易終止費（Q1'26 認列於利息及其他收入）", 2800, "百萬美元", "2026-02-27", "WBD 於 2026-02-27 終止合併協議，PSKY 代付終止費；過渡貸款承諾同日終止", SRC["term"], "Verified", ""),
  "mem_2025": ("付費會員數（2025 年底，公司說法「超過 325M」）", 325, "百萬", "2025-12-31", "Q4'25 股東信：With over 325M paid memberships；公司自 2025 年起停止揭露會員數與 ARM（10-K FY2025）", SRC["Q425"], "Interested-party", "公司自述；只給下限"),
  "ad_2025": ("2025 年廣告營收（公司說法「超過 15 億美元」，年增 2.5 倍以上）", 1500, "百萬美元", "FY2025", "Q4'25 股東信", SRC["Q425"], "Interested-party", "公司自述；只給下限"),
  "ad_2026g": ("2026 年廣告營收指引（Q3'26 由約 30 億下修到約 27 億）", 2700, "百萬美元", "FY2026", "Q3'26 股東信：部分廣告產品功能推出慢於預期", SRC["Q326"], "Interested-party", "公司指引"),
  "g_rev26": ("2026 年營收指引", 51100, "百萬美元", "FY2026", "Q3'26 股東信：約 511 億、年增 13%；Q4 指引 13,442、營業利益率 26.0%（含裁員約 120bp）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4rev": ("Q4'26 營收指引", 13442, "百萬美元", "Q4'26", "Q3'26 股東信摘要表", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4oi": ("Q4'26 營業利益指引", 3500, "百萬美元", "Q4'26", "Q3'26 股東信摘要表（營業利益率 26.0%）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_om26": ("2026 年營業利益率指引", 0.315, "比例", "FY2026", "Q3'26 股東信（含裁員約 30bp；2025 年 29.5%）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_fcf26": ("2026 年自由現金流指引", 12000, "百萬美元", "FY2026", "Q3'26 股東信：由約 125 億下修到約 120 億，主因 Q4 不動產交易", SRC["Q326"], "Interested-party", "公司指引"),
  "g_ratio": ("內容現金支出 ÷ 內容攤銷 指引", 1.1, "倍", "FY2026", "Q3'26 股東信：annual cash content spend to amortization ratio of ~1.1x", SRC["Q326"], "Interested-party", "公司指引"),
  "g_amort26": ("2026 年內容攤銷年增指引（約 10%）", 0.10, "比例", "FY2026", "Q4'25 股東信：content amortization growth of ~10% in 2026", SRC["Q425"], "Interested-party", "公司指引"),
  "genai": ("GenAI 製作工作流程已用於約 300 部作品（2026）", 300, "部", "2026", "Q2'26 股東信：以更低成本、更快交付更高品質；以後期製作為主；Q1'26 收購 InterPositive（GenAI 製片工具）", SRC["Q226"], "Interested-party", "公司說法；無成本金額"),
  "viewh": ("觀看時數年增（2026 上半年）", 0.02, "比例", "H1'26", "Q2'26 股東信：+2%（2025 年 +1.5%）；之後改為每年第一季公布一次", SRC["Q226"], "Interested-party", "公司自述"),
  "buyb_cap": ("剩餘買回授權", 22300, "百萬美元", "2026-09-30", "Q3'26 股東信；Q3 買回 63.9 百萬股、4.8B", SRC["Q326"], "Verified", ""),
  "beta_ss": ("β（StockAnalysis，5 年）", 1.59, "倍", "2026-12-18", "統計頁 Beta (5Y)；第二來源未取得", SRC["beta"], "Verified", ""),
  "rf": ("無風險利率（美國 10 年期公債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）", PXRF["tag"], ""),
  "cons_tp": ("共識目標價（美元）", 83.81, "美元", "2026-12-11", "StockAnalysis：平均 83.81（中位 81.50、低 57、高 126），共識評等 Buy", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev26": ("共識 FY2026 營收", 51130, "百萬美元", "2026-12-11", "StockAnalysis", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev27": ("共識 FY2027 營收", 56540, "百萬美元", "2026-12-11", "StockAnalysis 摘要框", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_eps27": ("共識 FY2027 EPS", 3.76, "美元", "2026-12-11", "StockAnalysis 摘要框（GAAP 口徑未標明）", SRC["cons"], "Interested-party", "賣方預估"),
  # 同業前瞻營收年增（PSG 成長比的分母；StockAnalysis forecast 頁摘要框「Revenue This Year／Next Year」平均共識；2026-12-21 擷取，頁面更新日見口徑欄）
  "pfg_dis27": ("同業前瞻營收年增：Disney FY2027E（2026-10～2027-09）", 0.0469, "比例", "FY2027E", "Revenue This Year 107.14B（FY2026 102.34B）；頁面更新 2026-12-16；會計年度 9 月底結束", "https://stockanalysis.com/stocks/dis/forecast/", "Interested-party", "賣方預估"),
  "pfg_dis28": ("同業前瞻營收年增：Disney FY2028E（2027-10～2028-09）", 0.0440, "比例", "FY2028E", "Revenue Next Year 111.85B（FY2027E 107.14B）；頁面更新 2026-12-16", "https://stockanalysis.com/stocks/dis/forecast/", "Interested-party", "賣方預估"),
  "pfg_spot": ("同業前瞻營收年增：Spotify FY2027E（曆年；報表歐元）", 0.1492, "比例", "FY2027E", "Revenue Next Year 22.42B（FY2026E 19.51B）；歐元口徑（不含匯率）；頁面更新 2026-11-09", "https://stockanalysis.com/stocks/spot/forecast/", "Interested-party", "賣方預估"),
  "pfg_googl": ("同業前瞻營收年增：Alphabet FY2027E（曆年）", 0.2776, "比例", "FY2027E", "Revenue Next Year 638.31B（FY2026E 499.62B）；頁面更新 2026-12-16", "https://stockanalysis.com/stocks/googl/forecast/", "Interested-party", "賣方預估"),
  "pfg_meta": ("同業前瞻營收年增：Meta FY2027E（曆年）", 0.2196, "比例", "FY2027E", "Revenue Next Year 313.32B（FY2026E 256.91B）；頁面更新 2026-12-11", "https://stockanalysis.com/stocks/meta/forecast/", "Interested-party", "賣方預估"),
  "pfg_ttwo27": ("同業前瞻營收年增：Take-Two FY2027E（2026-04～2027-03）", 0.3644, "比例", "FY2027E", "Revenue This Year 9.08B（FY2026 6.66B；GTA VI 上市年）；頁面更新 2026-11-23；會計年度 3 月底結束", "https://stockanalysis.com/stocks/ttwo/forecast/", "Interested-party", "賣方預估"),
  "pfg_ttwo28": ("同業前瞻營收年增：Take-Two FY2028E（2027-04～2028-03）", 0.0050, "比例", "FY2028E", "Revenue Next Year 9.13B（FY2027E 9.08B）；頁面更新 2026-11-23", "https://stockanalysis.com/stocks/ttwo/forecast/", "Interested-party", "賣方預估"),
  "cons_g27": ("共識 FY2027 營收年增（Netflix，對照用）", 0.1059, "比例", "FY2027E", "Revenue Next Year 56.54B（FY2026E 51.13B）；頁面更新 2026-12-11", SRC["cons"], "Interested-party", "賣方預估"),
  "mkt_drop": ("市場反應：Q2'26 財報後股價盤前跌逾 10%，距 2025-06 高點跌 44%", -0.44, "比例", "2026-07-17", "報導：成長放緩、觀看時數揭露減少、廣告層採用慢、華納兄弟競購失利；預期本益比約 20 倍（Disney 13.5、Comcast 6.6）", SRC["news_jul"], "Interested-party", "媒體轉述分析師說法"),
}
NOTFOUND = ["2025 年起各地區付費會員數與 ARM（公司停止揭露）", "各地區廣告營收", "GenAI 對內容製作成本的節省金額", "觀看時數按來源（自製、授權）的季度數字",
            "Q4 不動產交易的金額與性質（公司只說使 FCF 由約 125 億降到約 120 億）", "第二個 β 來源", "財報後 FY2028 共識（付費頁）"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc=""):
        rows.append([metric, val, unit, period, basis, src, RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            add(QLAB[k], v, "百萬股" if k == "dil" else "百萬美元", q, QBASIS.get(k, "US GAAP 合併"), "Netflix 股東信 " + q + "（" + SRC_Q[q] + "）", "Verified")
    for k, vals in REG.items():
        for q, v in zip(RQS, vals):
            add(REGLAB[k] + " 營收", v, "百萬美元", q, "股東信 F/X 中性營收調節表 As Reported 欄（含廣告）", "Netflix 股東信（" + REG_SRC[q] + "）", "Verified")
    for k, (m23, m24, arm) in MEM.items():
        add(REGLAB[k] + " 付費會員（期末）", m23, "百萬", "2023-12-31", "公司最後一次逐區揭露為 2024 年底", "Netflix Q4'24 股東信（" + SRC["Q424"] + "）", "Verified")
        add(REGLAB[k] + " 付費會員（期末）", m24, "百萬", "2024-12-31", "同上", "Netflix Q4'24 股東信（" + SRC["Q424"] + "）", "Verified")
        add(REGLAB[k] + " ARM（Q4'24）", arm, "美元／月", "Q4'24", "平均每付費會員月營收（含廣告）", "Netflix Q4'24 股東信（" + SRC["Q424"] + "）", "Verified")
    for k, (lab, vals) in YDATA.items():
        for y, v, u in zip(YYR, vals, YSRC):
            add(lab, v, "百萬美元", y, "US GAAP 合併", "Netflix 股東信（" + u + "）", "Verified")
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_netflix.csv")
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_netflix.csv", len(rows), "列")
