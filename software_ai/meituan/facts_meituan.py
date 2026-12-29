#!/usr/bin/env python3
"""美團（港交所 3690）事實總帳：build_meituan.py 匯入本檔的 Q 序列、年度序列與 SINGLE；單獨執行時寫出 data/facts_meituan.csv。
金額百萬人民幣（IFRS，會計年度＝曆年；公告原文為人民幣千元，本檔除以 1,000），股數百萬股，股價港元。擷取日 2026-12-19。
季度值：公告只列單季與前一年同季（2Q 公告另列上半年），1Q 與 4Q 由「上半年 − 2Q」「全年 − 上半年 − 3Q」推得（Derived，公式見 QBASIS）。
標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-12-19"
RET_MKT = "2026-12-19"   # 市場輸入（現價、匯率、rf、同業 P/S、相對倍數）的讀取日
SLUG, CODE = "meituan", "MEITUAN"
# 全批統一市場輸入（工作單 G14）：現價、匯率、rf 讀 data/px、data/market_params；同業 P/S 與相對倍數讀 data/relmult_hist/out。不寫死。
_DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC = PX.close(CODE)
PXUSDHKD = PX.fx("USDHKD")
PXUSDCNY = PX.fx("USDCNY")
PXRF = PX.rf("CN")
PXRF_HK = PX.rf("HK")
PXDATE = datetime.date.fromisoformat(PXC["date"])
FXH = PXUSDHKD["rate"] / PXUSDCNY["rate"]      # 1 人民幣折合港元（兩個美元匯率交叉）
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, SLUG + ".json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
RM_FILE = "software_ai/data/relmult_hist/out/meituan.json"
_PSF = f"peer_ps_{PX.DATE}_{SLUG}.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"][SLUG]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"BABA": ("阿里巴巴（BABA）", "US GAAP（ADS 美元計價，1 ADS＝8 股；營收人民幣由資料商換美元）", "中國電商與即時零售"),
          "PDD": ("拼多多（PDD）", "US GAAP（ADS 美元計價，1 ADS＝4 股；營收換美元）", "中國電商與即時零售"),
          "JD": ("京東（JD）", "US GAAP（ADS 美元計價，1 ADS＝2 股；營收換美元；含外賣新業務）", "中國電商與即時零售"),
          "TCOM": ("攜程（TCOM）", "US GAAP（ADS 美元計價，1 ADS＝1 股；營收換美元）", "旅遊與到店"),
          "TENCENT": ("騰訊（0700）", "IFRS（港元計價，營收人民幣；P/S 取資料商市值÷TTM 營收）", "中國網路平台"),
          "KUAISHOU": ("快手（1024）", "IFRS（港元計價，營收人民幣；P/S 取資料商市值÷TTM 營收）", "中國網路平台")}
_ROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, SLUG + ".csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"][SLUG]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _ROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

HK = "https://www1.hkexnews.hk/listedco/listconews/sehk/"
DOC = {
    "3Q26": HK + "2026/1127/2026112700341.pdf",     # 2026 第三季業績公告（2026-11-27）
    "2Q26": HK + "2026/0828/2026082800435.pdf",     # 2026 中期業績公告（2026-08-28）
    "FY25": HK + "2026/0326/2026032600964.pdf",     # 2025 年度業績公告（2026-03-26）
    "AR25": "https://www.hkexnews.hk/listedco/listconews/sehk/2026/0424/2026042400179.pdf",   # 2025 年報
    "FY24": "https://www.hkexnews.hk/listedco/listconews/sehk/2025/0321/2025032100436_c.pdf",  # 2024 年度業績公告（中文版）
    "MR11": "https://pdf.dfcfw.com/pdf/H2_AN202612041832387742_1.pdf",   # HKEX 股份發行人證券變動月報表（2026-11；轉載）
    "CALL3": "https://stockanalysis.com/quote/hkg/3690/transcripts/740598-q3-2026/",
    "SOOCHOW": "https://pdf.dfcfw.com/pdf/H3_AP202604041821024930_1.pdf",
    "HUAXING": "https://pdf.dfcfw.com/pdf/H3_AP202609011828886923_1.pdf",
    "BABA_Q": "https://news.10jqka.com.cn/20261120/c682042932.shtml",
    "BABA_SM": "https://finance.sina.cn/stock/jdts/2026-11-20/detail-inizkqie3938154.d.html",
    "JD_Q3": "https://finviz.com/news/423748/jdcom-announces-third-quarter-2026-results",
    "DRONE": "https://www.ithome.com/0/980/150.htm",
    "SA_STAT": "https://stockanalysis.com/quote/hkg/3690/statistics/",
    "YF": "https://finance.yahoo.com/quote/3690.HK/",
    "SA_FC": "https://stockanalysis.com/quote/hkg/3690/forecast/",
}
QS = ["1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
SRC_Q = {"1Q25": DOC["2Q26"], "2Q25": DOC["2Q26"], "3Q25": DOC["3Q26"], "4Q25": DOC["FY25"], "1Q26": DOC["2Q26"], "2Q26": DOC["2Q26"], "3Q26": DOC["3Q26"]}
N = None
# 百萬人民幣（公告千元 ÷ 1,000）。1Q25＝1H25 − 2Q25；4Q25＝FY2025 − 1H25 − 3Q25；1Q26＝1H26 − 2Q26（Derived）
QDATA = {
    "rev":     [86206.145, 91490.217, 95061.955, 92096.429, 91038.906, 104643.044, 115555.935],
    "clc_rev": [63973.733, 64997.020, 67020.708, 64834.633, 64063.286, 71530.555, 78282.468],
    "ni_rev":  [22232.412, 26493.197, 28041.247, 27261.796, 26975.620, 33112.489, 37273.467],
    "clc_oi":  [13491.480, 3721.130, -14071.010, -10045.683, -2029.942, 5668.275, 5704.330],
    "ni_oi":   [-2273.267, -1881.318, -1277.909, -4649.846, -2115.815, -1738.915, -1311.891],
    "una_oi":  [-652.103, -1613.462, -4410.431, -1378.718, -2324.054, -1238.194, -1651.817],
    "ogain":   [1418.138, 807.979, -96.233, 1147.738, 598.697, 3493.946, 1015.932],
    "oi":      [10566.110, 226.350, -19759.350, -16074.247, -6469.811, 2691.166, 2740.622],
    "cogs":    [54143.437, 61426.477, 70307.050, 67969.156, 65068.834, 69548.247, 77871.466],
    "sm":      [15199.035, 22168.650, 33840.668, 31725.691, 22968.519, 24723.345, 27023.213],
    "rd":      [5772.030, 6260.087, 6936.845, 7029.303, 7043.098, 7670.045, 7721.795],
    "ga":      [2627.017, 2678.950, 2957.804, 3652.661, 2938.393, 3238.070, 3310.887],
    "fin_inc": [491.358, 508.307, 513.372, 498.498, 481.926, 505.919, 494.613],
    "fin_cost": [-475.120, -430.214, -413.987, -567.481, -786.977, -806.365, -729.824],
    "eqm":     [18.453, 89.223, 9.541, -38.325, -502.001, -86.573, -303.239],
    "tax":     [543.921, 28.370, -1018.336, -1037.273, -449.605, 148.925, 131.657],
    "ni":      [10056.880, 365.296, -18632.088, -15144.282, -6827.258, 2155.222, 2070.515],
    "sbc":     [1707.846, 1387.416, 1558.306, 1348.283, 1383.006, 1918.583, 1912.063],
    "dep":     [2169.265, 2367.391, 2614.462, 2785.513, 2786.713, 2930.006, 3114.545],
    "amort":   [59.234, 67.225, 67.620, 68.329, 69.482, 81.274, 73.814],
    "adj_ebitda": [12301.686, 2781.961, -14841.897, -14024.955, -3049.429, 4098.050, 4580.551],
    "r_deliv": [25751.440, 23682.754, 23038.435, 23594.886, 25005.930, 27830.421, 29825.976],
    "r_merch": [36774.287, 39743.810, 41886.716, N, 38058.920, 42383.282, 46352.944],
    "r_prod":  [14308.694, 17915.775, 20505.269, N, 20972.102, 26667.325, 31131.424],
    "r_oth":   [9371.724, 10147.878, 9631.535, N, 7001.954, 7762.016, 8245.591],
}
QLAB = {"rev": "合併營收", "clc_rev": "核心本地商業營收（分部）", "ni_rev": "新業務營收（分部）", "clc_oi": "核心本地商業經營利潤（分部）",
        "ni_oi": "新業務經營利潤（虧損）（分部）", "una_oi": "未分配項目（含股票薪酬、收購無形資產攤銷、其他利得）",
        "ogain": "其他利得（虧損）淨額", "oi": "經營利潤（虧損）（IFRS）", "cogs": "營業成本", "sm": "銷售及營銷開支", "rd": "研發開支", "ga": "一般及行政開支",
        "fin_inc": "財務收入", "fin_cost": "財務成本", "eqm": "按權益法入賬之投資損益", "tax": "所得稅費用（負＝抵免）", "ni": "期間利潤（虧損）",
        "sbc": "以股份為基礎的薪酬", "dep": "物業、廠房及設備折舊", "amort": "無形資產攤銷（收購所得＋軟體及其他）", "adj_ebitda": "經調整 EBITDA（公司定義，非 IFRS）",
        "r_deliv": "按類型：配送服務", "r_merch": "按類型：商家服務（2026 年起分類；佣金＋在線營銷等）", "r_prod": "按類型：商品銷售", "r_oth": "按類型：其他（含利息收入）"}
QUNIT = {}
QBASIS = {"rev": "1Q25＝1H25−2Q25、4Q25＝FY2025−1H25−3Q25、1Q26＝1H26−2Q26（Derived；其餘季為公告單季值）",
          "tax": "所得稅費用為正、抵免為負", "adj_ebitda": "公司自訂非 IFRS 口徑", "sbc": "非現金費用；公司調節項",
          "r_merch": "2026 年起公告改按配送服務、商家服務、商品銷售、其他分類，2025 前三季為公告重編比較數；4Q25 只有舊分類（佣金 25,717、在線營銷 13,275、其他服務及銷售 29,509），不列",
          "una_oi": "公司分部附註：未分配項目含股票薪酬、收購無形資產攤銷、其他利得（虧損）與減值等"}

# 年度（FY2023–FY2025；FY2023 取 2024 年度業績公告比較欄，FY2024 取 2025 年度業績公告比較欄）
YYR = ["FY2023", "FY2024", "FY2025"]
YSRC = {"FY2023": DOC["FY24"], "FY2024": DOC["FY25"], "FY2025": DOC["FY25"]}
YDATA = {
    "y_rev": ("合併營收", [276744.954, 337591.576, 364854.746]),
    "y_clc": ("核心本地商業營收", [206906.932, 250247.496, 260826.094]),
    "y_ni": ("新業務營收", [69838.022, 87344.080, 104028.652]),
    "y_clc_oi": ("核心本地商業經營利潤", [38698.847, 52415.162, -6904.083]),
    "y_ni_oi": ("新業務經營虧損", [-20166.484, -7273.314, -10082.340]),
    "y_una": ("未分配項目", [-5116.976, -8296.892, -8054.714]),
    "y_oi": ("經營利潤（虧損）", [13415.387, 36844.956, -25041.137]),
    "y_np": ("年內利潤（虧損）", [13857.331, 35808.322, -23354.194]),
    "y_ebitda": ("經調整 EBITDA（公司定義）", [23878.018, 49119.400, -13783.205]),
    "y_adjni": ("經調整淨利潤（公司定義）", [23253.418, 43772.449, -18648.001]),
    "y_sbc": ("以股份為基礎的薪酬", [8383.353, 7582.693, 6001.867]),
    "y_dep": ("物業、廠房及設備折舊", [7687.823, 8181.701, 9936.631]),
    "y_amort": ("無形資產攤銷", [308.934, 239.649, 262.408]),
    "y_opcf": ("經營活動現金流量淨額", [40521.850, 57146.784, -13815.001]),
    "y_deliv": ("按類型（舊分類）：配送服務", [82190.980, 98065.260, 96067.515]),
    "y_comm": ("按類型（舊分類）：佣金", [76688.543, 95340.956, 105476.787]),
    "y_mkt": ("按類型（舊分類）：在線營銷服務", [40513.216, 49240.392, 51920.379]),
    "y_oth": ("按類型（舊分類）：其他服務及銷售（含利息收入）", [77352.215, 94944.968, 111390.065]),
}
YOPX = {   # FY2024、FY2025 費用與損益（2025 年度業績公告）
    "y_cogs": ("營業成本", {"FY2024": 207806.982, "FY2025": 253846.120}),
    "y_sm": ("銷售及營銷開支", {"FY2024": 63975.235, "FY2025": 102934.044}),
    "y_rd": ("研發開支", {"FY2024": 21053.601, "FY2025": 25998.265}),
    "y_ga": ("一般及行政開支", {"FY2024": 10729.203, "FY2025": 11916.432}),
    "y_ogain": ("其他利得淨額", {"FY2024": 3574.985, "FY2025": 3277.620}),
    "y_fin": ("財務收入減財務成本", {"FY2024": 1291.807 - 1337.038, "FY2025": 2011.535 - 1886.802}),
    "y_eqm": ("按權益法入賬之投資損益", {"FY2024": 1185.704, "FY2025": 78.892}),
    "y_tax": ("所得稅費用（負＝抵免）", {"FY2024": 2177.107, "FY2025": -1483.318}),
}

_PS = PSP
SINGLE_BASE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（收盤，港元）", PXC["close"], "港元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）", "Yahoo Finance（GitHub Actions）", "Verified", ""),
  "fxh": ("港元兌人民幣（1 人民幣折合港元）", FXH, "港元/人民幣", PXUSDHKD["date"], f"美元兌港元 {PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {PXUSDCNY['rate']:.4f}（兩者同日 Yahoo Finance 收盤交叉）", "Yahoo Finance（GitHub Actions）（FX_USDHKD、FX_USDCNY）", "Derived", ""),
  "fxu": ("人民幣兌美元（1 美元折合人民幣）", PXUSDCNY["rate"], "人民幣/US$", PXUSDCNY["date"], "收盤（Yahoo Finance 日線）", "Yahoo Finance（GitHub Actions）", "Verified", ""),
  "sh_b": ("已發行 B 類股份（2026-11 月底，不含庫藏股）", 5596.360975, "百萬股", "2026-11-30", "HKEX 證券變動月報表（2026-12-04 申報）：月內期權行使發行 2,200 股；回購待註銷 2,924,800 股（2026-06-29、06-30）", DOC["MR11"], "Verified", ""),
  "sh_a": ("A 類股份（最後實際可行日期）", 579.152986, "百萬股", "2026-03-26", "2025 年報：A 類（不同投票權）股份合計；A 類只會轉為 B 類，總股數不變（2025-12-31 為 579,439,171）", DOC["AR25"], "Verified", ""),
  "bb_pend": ("回購待註銷 B 類股份", 2.9248, "百萬股", "2026-06-30", "2026-06 回購 2,924,800 股（總價約 199.76 百萬港元），截至 2026-11 月底仍待註銷", DOC["2Q26"], "Verified", ""),
  "sh_dec25": ("已發行股份總數（含 A 類，2025-12-31）", 6111.665005, "百萬股", "2025-12-31", "A 類 579,439,171＋B 類 5,532,225,834；含 2025-05 回購 3,018,700 股（2026-03-05 註銷）", DOC["AR25"], "Verified", ""),
  "wb_fy24": ("加權平均股數 FY2024（基本／攤薄）", 6125.058, "百萬股", "FY2024", "基本 6,125.058、攤薄 6,225.689（攤薄調整 100.6，＝1.64%）", DOC["FY25"], "Verified", ""),
  "wb_h125": ("加權平均股數 1H25（基本／攤薄）", 6061.019, "百萬股", "1H25", "基本 6,061.019、攤薄 6,154.578（攤薄調整 93.6，＝1.54%）；1H26 與 FY2025 為虧損期，攤薄＝基本", DOC["2Q26"], "Verified", ""),
  "cash": ("現金及現金等價物", 104143.179, "百萬人民幣", "2026-09-30", "簡明合併財務狀況表", DOC["3Q26"], "Verified", ""),
  "st_inv": ("短期理財投資", 53384.193, "百萬人民幣", "2026-09-30", "同上", DOC["3Q26"], "Verified", ""),
  "lt_inv": ("長期理財投資", 76.995, "百萬人民幣", "2026-09-30", "同上", DOC["3Q26"], "Verified", ""),
  "rcash": ("受限制現金（不計入，DCF 規格 3a）", 27156.258, "百萬人民幣", "2026-09-30", "同上；多為支付業務客戶備付金", DOC["3Q26"], "Verified", ""),
  "fvtpl": ("以公允價值計量且變動計入損益的其他金融投資（非流動）", 28306.102, "百萬人民幣", "2026-09-30", "同上", DOC["3Q26"], "Verified", ""),
  "fvoci": ("以公允價值計量且變動計入其他綜合收益的其他金融投資", 24991.866, "百萬人民幣", "2026-09-30", "同上；3Q26 智譜（Z.AI）、宇樹公允價值變動使其他綜合收益減 12.2 十億", DOC["3Q26"], "Verified", ""),
  "eqinv": ("按權益法入賬之投資", 14543.557, "百萬人民幣", "2026-09-30", "同上", DOC["3Q26"], "Verified", ""),
  "bor": ("借款（非流動 25,091.1＋流動 8,660.6）", 33751.650, "百萬人民幣", "2026-09-30", "同上；帳面值", DOC["3Q26"], "Verified", ""),
  "notes": ("應付票據（非流動 45,544.9＋流動 584.0）", 46128.921, "百萬人民幣", "2026-09-30", "同上；帳面值。2025-11 發行 2.55% 人民幣 2030、3.10% 人民幣 2035、4.500% 美元 2031、4.750% 美元 2032、5.125% 美元 2035 等（2025 年報）", DOC["3Q26"], "Verified", ""),
  "lease": ("租賃負債（非流動 5,094.2＋流動 2,992.7）", 8086.964, "百萬人民幣", "2026-09-30", "同上；IFRS 16", DOC["3Q26"], "Verified", ""),
  "nci": ("非控制性權益（負值＝虧損）", -57.314, "百萬人民幣", "2026-09-30", "同上", DOC["3Q26"], "Verified", ""),
  "ppe": ("物業、廠房及設備（帳面）", 45040.278, "百萬人民幣", "2026-09-30", "2025-12-31 為 38,705.474", DOC["3Q26"], "Verified", ""),
  "ppe25": ("物業、廠房及設備（帳面，2025-12-31）", 38705.474, "百萬人民幣", "2025-12-31", "同上比較欄", DOC["3Q26"], "Verified", ""),
  "pay_m": ("應付商家款項", 28927.283, "百萬人民幣", "2026-09-30", "營運負債（結算浮存），不列類債", DOC["3Q26"], "Verified", ""),
  "adv_u": ("交易用戶預付款", 12647.101, "百萬人民幣", "2026-09-30", "營運負債；對應的備付金在受限制現金（已不計入）", DOC["3Q26"], "Verified", ""),
  "capex25": ("資本開支 FY2025", 19190, "百萬人民幣", "FY2025", "東吳證券 2025 年報點評引現金流量表「資本開支 191.9 億元」；年報現金流量表本次未讀到（WebFetch 截斷）", DOC["SOOCHOW"], "Interested-party", "賣方研究轉引；未回原文逐字核對"),
  "opcf_3q": ("經營活動現金流量淨額 3Q26", 4783.973, "百萬人民幣", "3Q26", "1H26 2,719.085（2Q26 9,733.444）", DOC["3Q26"], "Verified", ""),
  "emp": ("全職員工", 111298, "人", "2025-12-31", "2025 年報", DOC["AR25"], "Verified", ""),
  "beta_sa": ("β（StockAnalysis，5 年）", 0.24, "倍", "2026-10-24", "頁面快取日 2026-10-24；與 Yahoo Finance「Beta (5Y Monthly) 0.24」相同（同一類資料商口徑，對美國大盤；有效獨立路徑 1）", DOC["SA_STAT"], "Verified", ""),
  "beta_yf": ("β（Yahoo Finance，5 年月）", 0.24, "倍", "2026-10-27", "頁面快取日 2026-10-27", DOC["YF"], "Verified", ""),
  "rf": ("無風險利率（中國 10 年期國債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）", PXRF["tag"], PXRF.get("note") or ""),
  "rf_hk": ("無風險利率（香港 10 年期政府債，對照）", PXRF_HK["value"], "比例", PXRF_HK["date"], "殖利率；只作敏感度對照", f"software_ai/data/market_params_{PX.DATE}.json（{PXRF_HK['source']}）", PXRF_HK["tag"], PXRF_HK.get("note") or ""),
  "cons_tp": ("共識平均目標價（38 位分析師）", 110.45, "港元", "2026-09-07", "StockAnalysis 預測頁，分析師資料更新 2026-09-07（3Q26 財報前；頁面幣別標示 $，股票以港元交易）；中位 110.86、低 63.49、高 153.57", DOC["SA_FC"], "Interested-party", "賣方預估"),
  "cons_rev26": ("共識營收 FY2026E", 417000, "百萬人民幣", "FY2026", "StockAnalysis 預測頁（2026-09-07 資料）；區間 408.2–423.7 十億", DOC["SA_FC"], "Interested-party", "賣方預估"),
  "cons_rev27": ("共識營收 FY2027E", 472450, "百萬人民幣", "FY2027", "同上（摘要卡）", DOC["SA_FC"], "Interested-party", "賣方預估"),
  "hx_clc27": ("華興證券：核心本地商業調整後經營利潤 FY2027E", 35842, "百萬人民幣", "FY2027", "2026-08-31 報告（2026E 10,841、2028E 49,752）；目標價 102 港元（15 倍 2027E）", DOC["HUAXING"], "Interested-party", "賣方預估"),
  "hx_ue3q": ("華興證券：外賣每單經營利潤估計 3Q26", 0.11, "人民幣／單", "3Q26", "2Q26 約 +0.19、1Q26 約 −1；閃購約 −0.4；管理層長期目標每日 1 億單、每單 1 元（報告轉述）", DOC["HUAXING"], "Interested-party", "賣方估計；公司未揭露每單利潤"),
  "hx_orders": ("華興證券：外賣日均單量假設 2026E", 67, "百萬單／日", "FY2026", "2025A 67、2027E 71、2028E 74（賣方模型假設，非公司揭露）", DOC["HUAXING"], "Interested-party", "賣方假設"),
  "baba_sm": ("阿里巴巴 9 月季（FY2027 Q2）銷售及市場費用", 41341, "百萬人民幣", "2026-09 季", "年減 37.8%（上年同期 66,500），季減約 25.2 十億；占營收由 26.6% 降至 15.1%；管理層目標：即時零售明年虧損減半、FY2029（2028-04 至 2029-03）轉盈", DOC["BABA_SM"], "Interested-party", "競爭者管理層說法經媒體轉述"),
  "baba_qc": ("阿里巴巴中國即時零售收入（9 月季）", 58757, "百萬人民幣", "2026-09 季", "年增 22%（上年同期 48,126）；虧損金額未揭露，稱持續收窄", DOC["BABA_Q"], "Interested-party", "媒體轉述"),
  "jd_new": ("京東新業務經營虧損 3Q26", -9642, "百萬人民幣", "3Q26", "上年同期 −15,736；新業務營收 7,831（上年 15,592）；營銷費用年減 26.2%", DOC["JD_Q3"], "Verified", ""),
  "drone": ("美團無人機累計配送訂單", 1.0, "百萬單", "2026-06-30", "「超過 100 萬單」；服務城市深圳、北京、上海、廣州、香港、杜拜", DOC["DRONE"], "Interested-party", "公司活動新聞稿經媒體轉述"),
  "catpaw": ("AI 商家經營工作台（妙手／CatPaw）服務商家數", 2.0, "百萬家", "3Q26", "3Q26 業績電話會議；小團（消費者 AI 助手）十一假期使用者較五一增逾 60%（無基數）", DOC["CALL3"], "Interested-party", "管理層自揭 KPI"),
  "aicapex": ("管理層：AI 相關資本開支（定性）", 0, "—", "2027", "電話會議：預期明年 AI 相關資本開支低於今年（無金額）", DOC["CALL3"], "Interested-party", "管理層說法"),
  "guide_q4": ("公司展望（4Q26，定性）", 0, "—", "4Q26", "配送成本冬季與年底仍有季節性壓力；外賣單位經濟 9、10 月改善、4Q 較 2Q、3Q 明顯改善；無數值指引", DOC["CALL3"], "Interested-party", "管理層說法"),
  **{f"ps_{k.lower()}": (f"同業 P/S（TTM 營收口徑）：{k}", v["ps"], "倍", v["d"], f"{PSP['as_of']} 現價口徑；資料日早於現價日者於 Val 標逾期；Comparable 主腿", _PS["source"], "Derived", "") for k, v in _PS.get("peers", {}).items()},
}
SINGLE = SINGLE_BASE
NOTFOUND = ["交易用戶數、活躍商家數、外賣與即時零售訂單量、GTV（公司年報與季報只稱創新高、不給數字；賣方估計日均約 67 百萬單）",
            "外賣每單經營利潤（公司未揭露；只有賣方估計，Interested-party）",
            "季度資本開支金額（季報未列；9M26 以上半年實績 × 1.5 推算，Derived）",
            "騎手社保與職業傷害保險的年度成本（公司只稱全國推行，無金額）",
            "阿里巴巴即時零售與京東外賣的單獨虧損金額（阿里只給收入與方向；京東只給新業務合計）",
            "AI 推論成本、GPU 數量與小團／CatPaw 呼叫量（公司未揭露）",
            "第二個獨立 β 來源（StockAnalysis 與 Yahoo Finance 同為 0.24，視為同一路徑）",
            "3Q26 財報後的賣方共識目標價（StockAnalysis 預測頁資料停在 2026-09-07）",
            "中國 10 年期國債官方收盤值（現讀 Trading Economics 讀數）"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc="", ret=None):
        rows.append([metric, val, unit, period, basis, src, ret or RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            if v is None:
                continue
            tag = "Derived" if q in ("1Q25", "4Q25", "1Q26") else "Verified"
            add(QLAB[k], v, QUNIT.get(k, "百萬人民幣"), q, QBASIS.get(k, "IFRS 合併；非控制性權益併入合計") + ("；本季由上半年或全年減其他季推得" if tag == "Derived" else ""),
                "美團業績公告 " + q + "（" + SRC_Q[q] + "）；頁：簡明合併損益表、分部資料、非國際財務報告準則調節", tag)
    for k, (lab, vals) in YDATA.items():
        for y, v in zip(YYR, vals):
            add(lab, v, "百萬人民幣", y, "IFRS 合併", "美團 " + y + " 業績公告或次年比較欄（" + YSRC[y] + "）", "Verified")
    for k, (lab, d) in YOPX.items():
        for y, v in d.items():
            add(lab, round(v, 3), "百萬人民幣", y, "IFRS 合併", "美團 2025 年度業績公告（" + DOC["FY25"] + "）", "Verified")
    MKT = {"px", "fxh", "fxu", "rf", "rf_hk"} | {k for k in SINGLE if k.startswith("ps_")}
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i, RET_MKT if k in MKT else None)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_meituan.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_meituan.csv", len(rows), "列")
