#!/usr/bin/env python3
"""阿里巴巴集團（港交所 9988；美國 ADS BABA，1 ADS＝8 股）事實總帳：build_alibaba.py 匯入本檔的季度序列、新分部序列、年度序列與 SINGLE；
單獨執行時寫出 data/facts_alibaba.csv。
金額百萬人民幣（US GAAP），會計年度結束於 3 月 31 日（FY2027＝2026-04-01～2027-03-31）。股數百萬股。擷取日 2026-12-21。
原文：SEC EDGAR 6-K 附件 99.1（公司業績公告全文，與港交所公告同文），網址見 SRC。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-12-21"
_DATA = os.path.join(HERE, "..", "data")
ROOT = os.path.dirname(os.path.dirname(HERE))
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXUSDHKD = PX.fx("USDHKD")
PXUSDCNY = PX.fx("USDCNY")
PXRF = PX.rf("CN")
PXADS = PX.close("BABA")                   # 美國 ADS 收盤（對照用）
# 港股 9988.HK 收盤：每週換價檔 data/px/closes_<日>.csv 有 ALIBABA 列時優先用（接上每週換價後）；
# 目前該檔只列 ADS，改讀本批收盤檔（Yahoo）。兩者都是建置時讀檔、不寫死。
CLOSES_EXTRA = "markets/invest_map/data/closes_extra_20261221_b1.csv"
try:
    _w = PX.close("ALIBABA")
    PXC = {"close": _w["close"], "date": _w["date"], "source": f"software_ai/data/px/closes_{PX.DATE}.csv（{_w['source']}）"}
except KeyError:
    _rows = [r for r in csv.DictReader(open(os.path.join(ROOT, CLOSES_EXTRA), encoding="utf-8-sig")) if r["symbol"] == "9988.HK" and r["date"] <= PXADS["date"]]
    _last = max(_rows, key=lambda r: r["date"])
    PXC = {"close": round(float(_last["close"]), 4), "date": _last["date"], "source": f"{CLOSES_EXTRA}（Yahoo Finance 日線收盤 9988.HK，交易所當地日期）"}
assert PXC["date"] == PXADS["date"], "港股與 ADS 收盤日不一致"
PXDATE = datetime.date.fromisoformat(PXC["date"])
FXH = PXUSDHKD["rate"] / PXUSDCNY["rate"]      # 1 人民幣折合港元
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, "alibaba.json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
_PSF = f"peer_ps_{PX.DATE}_alibaba.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"]["alibaba"]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"PDD": ("拼多多（PDD）", "US GAAP（ADS 美元計價，營收資料商換美元）", "中國電商"), "JD": ("京東（JD）", "US GAAP（ADS 美元計價，營收資料商換美元）", "中國電商"),
          "MEITUAN": ("美團（3690）", "IFRS（港元計價，營收人民幣以現價日匯率換港元）", "中國即時零售與本地生活"),
          "TENCENT": ("騰訊（0700）", "IFRS（港元計價；P/S 取市值÷TTM 營收）", "中國雲與 AI 平台"), "BIDU": ("百度（BIDU）", "US GAAP（ADS 美元計價）", "中國雲與 AI 平台"),
          "AMZN": ("Amazon（AMZN）", "US GAAP（美元）", "全球電商與雲")}
_PROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, "alibaba.csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"]["alibaba"]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _PROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

E = "https://www.sec.gov/Archives/edgar/data/1577552/"
SRC = {
    "FY27Q2": E + "000110465926130115/tm2630263d1_ex99-1.htm", "FY27Q1": E + "000110465926099220/tm2623667d1_ex99-1.htm",
    "FY26Q4": E + "000110465926060224/tm2614494d1_ex99-1.htm", "FY26Q3": E + "000110465926032060/tm269353d1_ex99-1.htm",
    "FY26Q2": E + "000110465925115949/tm2532163d1_ex99-1.htm", "FY26Q1": E + "000110465925085638/tm2524743d1_ex99-1.htm",
    "FY25Q4": E + "000110465925049400/tm2515233d1_ex99-1.htm", "FY25Q3": E + "000110465925015648/tm257183d1_ex99-1.htm",
    "20F_n22": E + "000119312526231755/R33.htm（20-F FY2026 附註 22 無擔保優先票據）",
    "int27": "https://www.sec.gov/Archives/edgar/data/1577552/ 之 2026-12-01 6-K 附件 99.1（FY2027 期中報告，tm2630976d1_ex99-1.pdf）",
    "mr1130": E + "000110465926134524/tm2631280d1_ex99-1.htm", "mr1031": E + "000110465926122960/tm2629111d1_ex99-1.htm",
    "call": "https://www.nasdaq.com/articles/alibaba-baba-q2-2027-earnings-call-transcript",
    "capex_std": "https://www.thestandard.com.hk/innovation/article/331959/Alibaba-to-exceed-planned-AI-spending-and-says-margin-is-secondary",
    "capex_tnw": "https://thenextweb.com/news/alibaba-10-2bn-share-placement-ai-infrastructure",
    "beta": "https://stockanalysis.com/stocks/baba/statistics/", "cons": "https://stockanalysis.com/stocks/baba/forecast/",
}
# 季度：FY25Q3（2024-12 季）～FY27Q2（2026-09 季）；各季取該季業績公告「三個月」欄
QS = ["FY25Q3", "FY25Q4", "FY26Q1", "FY26Q2", "FY26Q3", "FY26Q4", "FY27Q1", "FY27Q2"]
QEND = ["2024-12", "2025-03", "2025-06", "2025-09", "2025-12", "2026-03", "2026-06", "2026-09"]
SRC_Q = {q: SRC[q] for q in QS}
N = None
QDATA = {  # 百萬人民幣（US GAAP 合併損益表、非 GAAP 調節表、自由現金流調節表）
    "rev":   [280154, 236454, 247652, 247795, 284843, 243380, 268953, 271519],
    "cogs":  [162524, 145626, 136429, 150781, 169534, 159392, 166096, 168476],
    "pd":    [14662, 14934, 15001, 17095, 15480, 18957, 22529, 22632],
    "sm":    [42675, 36179, 53178, 66496, 71934, 53415, 47625, 41341],
    "ga":    [10851, 10331, 7398, 7380, 8355, 9949, 12708, 10097],
    "amort": [2062, 833, 807, 826, 841, 2605, 665, 656],
    "gwimp": [6171, 0, 0, 0, 9515, 0, 4458, 0],
    "ogain": [-4, -86, 149, 148, 1461, 90, 289, 799],
    "oi":    [41205, 28465, 34988, 5365, 10645, -848, 15161, 29116],
    "invinc": [11146, -7516, 17376, 20092, 16221, 33823, 9004, 73305],
    "intexp": [-2485, -2496, -2478, -2517, -2557, -2241, -2352, -2739],
    "othinc": [4588, 20, 348, 981, -434, 623, 495, 888],
    "pbt":   [54454, 18473, 50234, 23921, 23875, 31357, 22308, 100570],
    "tax":   [11149, 6854, 8865, 5550, 8460, 7170, 12798, 37126],
    "eqm":   [3129, 354, 1013, 2241, 216, -685, 934, 976],
    "ni":    [46434, 11973, 42382, 20612, 15631, 23502, 10444, 64420],
    "ni_att": [48945, 12382, 43116, 20990, 16322, 25476, 10537, 64535],
    "sbc":   [3414, 2781, 3194, 2882, 2396, 2708, 2962, 2864],
    "ebita": [54853, 32616, 38844, 9073, 23397, 5102, 27329, 32636],
    "dep":   [7201, 9167, 6891, 8183, 10660, 11333, 11814, 13419],
    "capex": [31369, 23993, 38629, 31428, 25376, 26588, 67660, 50463],
    "ocf":   [70915, 27520, 20672, 10099, 36032, 9410, 22945, 15690],
    "fcf":   [39020, 3743, -18815, -21840, 11346, -17300, -44670, -34472],
}
QDERIV = {("othinc", "FY26Q3"): "稅前利益 − 營業利益 − 利息及投資收益 − 利息費用（該季公告損益表此列未擷取到，以恆等式推得）"}
QLAB = {"rev": "合併營收", "cogs": "營業成本", "pd": "產品開發費用", "sm": "銷售及市場費用", "ga": "一般及行政費用", "amort": "無形資產攤銷（含減值）",
        "gwimp": "商譽減值", "ogain": "其他利得（損失）淨額", "oi": "營業利益（US GAAP）", "invinc": "利息及投資收益淨額（含市值變動）", "intexp": "利息費用",
        "othinc": "其他收入淨額", "pbt": "稅前利益（未含權益法損益）", "tax": "所得稅", "eqm": "權益法投資損益（含螞蟻集團，晚一季入帳）", "ni": "淨利（合計）",
        "ni_att": "普通股股東應佔淨利", "sbc": "非現金股份基礎薪酬（調節項）", "ebita": "經調整 EBITA（公司定義，非 GAAP）",
        "dep": "折舊（物業及設備折舊與減值、土地使用權租賃成本；調整後 EBITDA − 調整後 EBITA）", "capex": "購置物業及設備（自由現金流定義，不含辦公園區）",
        "ocf": "經營活動現金流量淨額", "fcf": "自由現金流（公司定義，非 GAAP）"}
QUNIT = {}
QBASIS = {"ebita": "公司非 GAAP 口徑：營業利益加回非現金股份薪酬、無形資產攤銷、商譽減值及其他", "dep": "公司非 GAAP 調節表列示",
          "capex": "現金口徑（自由現金流調節表）；公告另列『資本支出』總額（例：FY27 上半年 118,155）", "fcf": "經營現金流 − 購置物業及設備 − 買家保障金變動"}

# 新分部（FY27Q1 起實施；公告重編前一年同季）：FY26Q1、FY26Q2、FY27Q1、FY27Q2 四季
SQS = ["FY26Q1", "FY26Q2", "FY27Q1", "FY27Q2"]
SEG = {  # 營收
    "cmr":   [89199, 78855, 82547, 75033], "dsl": [31675, 25119, 28353, 23464], "cne": [120874, 103974, 110900, 98497],
    "qc":    [36725, 48126, 53295, 58757], "intl": [28177, 27879, 27761, 25723], "ws": [13036, 13450, 13906, 14260],
    "ecg":   [198812, 193429, 205862, 197237], "cloud": [33418, 39914, 48437, 60973], "ail": [2882, 2940, 3338, 4435],
    "oth":   [28629, 29118, 28803, 27714], "unal": [519, 577, 783, 542], "elim": [-16608, -18183, -18270, -19382],
    "srev":  [247652, 247795, 268953, 271519],
    # 經調整 EBITA
    "e_ecg": [39988, 11336, 39749, 38851], "e_cloud": [2419, 4000, 5628, 8838], "e_ail": [-3224, -3435, -13861, -10503],
    "e_oth": [687, -994, -3343, -3301], "e_unal": [-419, -1221, -163, -623], "e_elim": [-607, -613, -681, -626],
}
SEGLAB = {"cmr": "中國電商：客戶管理收入（CMR）", "dsl": "中國電商：直營、物流及其他", "cne": "中國電商（淘天）", "qc": "中國即時零售（淘寶閃購、盒馬等）",
          "intl": "國際電商（AliExpress、Trendyol、Lazada 等）", "ws": "全球批發（1688、Alibaba.com）", "ecg": "阿里巴巴電商集團（合計）",
          "cloud": "AI 雲與算力服務（阿里雲＋平頭哥）", "ail": "AI 實驗室與應用（通義千問模型、千問 App、QwenWork）", "oth": "所有其他", "unal": "未分配",
          "elim": "分部間抵銷", "srev": "合併營收（分部表）", "e_ecg": "經調整 EBITA：電商集團", "e_cloud": "經調整 EBITA：AI 雲與算力服務",
          "e_ail": "經調整 EBITA：AI 實驗室與應用", "e_oth": "經調整 EBITA：所有其他", "e_unal": "經調整 EBITA：未分配", "e_elim": "經調整 EBITA：分部間抵銷"}

# 年度（FY2024–FY2026）：FY2024、FY2025 取 FY2025 年度公告；FY2026 取 FY2026 年度公告
YYR = ["FY2024", "FY2025", "FY2026"]
YSRCU = [SRC["FY25Q4"], SRC["FY26Q4"], SRC["FY26Q4"]]
YDATA = {
    "y_rev": ("合併營收", [941168, 996347, 1023670]),
    "y_cogs": ("營業成本", [586323, 598285, 616136]),
    "y_pd": ("產品開發費用", [52256, 57151, 66533]),
    "y_sm": ("銷售及市場費用", [115141, 144021, 245023]),
    "y_ga": ("一般及行政費用", [41985, 44239, 33082]),
    "y_amort": ("無形資產攤銷及減值", [21592, 6336, 5079]),
    "y_gwimp": ("商譽減值", [10521, 6171, 9515]),
    "y_ogain": ("其他利得（損失）淨額", [0, 761, 1848]),
    "y_oi": ("營業利益", [113350, 140905, 50150]),
    "y_pbt": ("稅前利益（未含權益法損益）", [101596, 155455, 129387]),
    "y_tax": ("所得稅", [22529, 35445, 30045]),
    "y_eqm": ("權益法投資損益", [-7735, 5966, 2785]),
    "y_ni": ("淨利（合計）", [71332, 125976, 102127]),
    "y_att": ("普通股股東應佔淨利", [79741, 129470, 105904]),
    "y_sbc": ("非現金股份基礎薪酬", [18546, 13970, 11180]),
    "y_ebita": ("經調整 EBITA", [165028, 173065, 76416]),
    "y_dep": ("折舊（調整後 EBITDA − 調整後 EBITA）", [26640, 29260, 37067]),
    "y_ebitda": ("經調整 EBITDA", [191668, 202325, 113483]),
    "y_capex": ("購置物業及設備（自由現金流定義）", [27579, 84278, 122021]),
    "y_ocf": ("經營活動現金流量淨額", [182593, 163509, 76213]),
    "y_fcf": ("自由現金流", [156210, 73870, -46609]),
}

SINGLE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（9988.HK 收盤，港元）", PXC["close"], "港元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）", PXC["source"], "Verified", ""),
  "px_ads": ("ADS 收盤（BABA，美元；1 ADS＝8 股）", PXADS["close"], "美元", PXADS["date"], "收盤；對照港股（ADS ÷ 8 x 美元兌港元）", f"software_ai/data/px/closes_{PX.DATE}.csv（{PXADS['source']}）", "Verified", ""),
  "fxh": ("港元兌人民幣（1 人民幣折合港元）", FXH, "港元/人民幣", PXUSDHKD["date"], f"美元兌港元 {PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {PXUSDCNY['rate']:.4f}（同日 Yahoo 收盤交叉）", f"software_ai/data/px/closes_{PX.DATE}.csv", "Derived", ""),
  "fxu": ("人民幣兌美元（1 美元折合人民幣）", PXUSDCNY["rate"], "人民幣/US$", PXUSDCNY["date"], "收盤（Yahoo Finance 日線）", f"software_ai/data/px/closes_{PX.DATE}.csv（{PXUSDCNY['source']}）", "Verified", ""),
  "sh_iss": ("已發行股份（2026-11-30，港交所股份發行人月報表）", 19916.161114, "百萬股", "2026-11-30", "19,916,161,114 股（庫存股 0）；10 月底 19,901,959,514；含為股份獎勵計劃預先發行、尚未歸屬的股份", SRC["mr1130"], "Verified", ""),
  "sh_basic_q2": ("FY27Q2 加權平均基本股數", 19127, "百萬股", "FY27Q2", "含 2026 年 8 月配售 710 百萬股的部分期間", SRC["FY27Q2"], "Verified", ""),
  "sh_dil_q2": ("FY27Q2 加權平均攤薄股數", 19777, "百萬股", "FY27Q2", "含股份獎勵與可轉債攤薄", SRC["FY27Q2"], "Verified", ""),
  "sh_basic_h1": ("FY27 上半年加權平均基本股數", 18899, "百萬股", "FY27 上半年", "", SRC["FY27Q2"], "Verified", ""),
  "placing": ("2026 年 8 月配售新股", 710, "百萬股", "2026-08", "每股 112.70 港元、總額 80.0 十億港元、淨額約 79.7 十億港元；公司稱所得全數用於 AI 能力（含基礎設施）", SRC["FY27Q2"], "Verified", ""),
  "cash": ("現金及現金等價物", 192143, "百萬人民幣", "2026-09-30", "合併資產負債表", SRC["FY27Q2"], "Verified", ""),
  "sti": ("短期投資", 168017, "百萬人民幣", "2026-09-30", "同上", SRC["FY27Q2"], "Verified", ""),
  "liq": ("現金及其他流動投資（公司定義，不含受限現金）", 487929, "百萬人民幣", "2026-09-30", "現金及等價物＋短期投資＋列於權益證券及其他投資中的其他財務投資（可自由動用者）", SRC["FY27Q2"], "Interested-party", "公司自訂口徑"),
  "restr": ("受限現金及託管應收款", 40635, "百萬人民幣", "2026-09-30", "DCF 規格第 3a 節：受限現金排除", SRC["FY27Q2"], "Verified", ""),
  "eqsec_c": ("權益證券及其他投資（流動）", 67081, "百萬人民幣", "2026-09-30", "含部分其他財務投資", SRC["FY27Q2"], "Verified", ""),
  "eqsec_nc": ("權益證券及其他投資（非流動）", 403249, "百萬人民幣", "2026-09-30", "上市股權以公允價值、非上市多以計量替代法", SRC["FY27Q2"], "Verified", ""),
  "eqm_inv": ("權益法投資（含螞蟻集團 33%）", 192558, "百萬人民幣", "2026-09-30", "帳面值；螞蟻集團未上市", SRC["FY27Q2"], "Verified", ""),
  "cbb": ("銀行借款（流動）", 23250, "百萬人民幣", "2026-09-30", "帳面值", SRC["FY27Q2"], "Verified", ""),
  "ncbb": ("銀行借款（非流動）", 66241, "百萬人民幣", "2026-09-30", "帳面值", SRC["FY27Q2"], "Verified", ""),
  "notes_bv": ("無擔保優先票據帳面值（非流動）", 114577, "百萬人民幣", "2026-09-30", "合併資產負債表帳面值", SRC["FY27Q2"], "Verified", ""),
  "notes_usd": ("無擔保優先票據面額：美元部分（12 檔合計）", 14650, "百萬美元", "2026-03-31", "20-F 附註 22 逐檔面額相加：2,550＋1,000＋1,500＋700＋1,150＋1,000＋1,000＋1,750＋1,500＋500＋1,000＋1,000；截至 2026-03-31 面額合計折合 118,210、未攤銷折價與發行成本 725（百萬人民幣）", SRC["20F_n22"], "Verified", ""),
  "notes_rmb": ("無擔保優先票據面額：人民幣部分（4 檔合計）", 17000, "百萬人民幣", "2026-03-31", "同上：8,400＋5,000＋2,500＋1,100", SRC["20F_n22"], "Verified", ""),
  "conv_bv": ("可轉換無擔保優先票據帳面值（非流動）", 54298, "百萬人民幣", "2026-09-30", "合併資產負債表帳面值", SRC["FY27Q2"], "Verified", ""),
  "conv_disc": ("可轉換票據未攤銷折價與發行成本（2024 年票 253＋2025 年票 223）", 476, "百萬人民幣", "2026-09-30", "期中報告附註 12", SRC["int27"], "Verified", ""),
  "exch_bv": ("可交換債券帳面值（非流動）", 8843, "百萬人民幣", "2026-09-30", "帳面值（轉換權分拆後）", SRC["FY27Q2"], "Verified", ""),
  "exch_hkd": ("可交換債券面額", 12000, "百萬港元", "2026-09-30", "期中報告附註 13：aggregate principal amount of approximately HK$12 billion（約數），2032-07-09 到期", SRC["int27"], "Verified", ""),
  "fxu_bs": ("人民幣兌美元（1 美元折合人民幣，2026-09-30；外幣債務面額換算用）", 6.7045, "人民幣/US$", "2026-09-30", "公司公告便利換算匯率（聯準會 H.10，2026-09-30）；以此換算的優先票據面額減帳面值約 644，與 2026-03-31 的未攤銷折價 725 逐期攤銷相符", SRC["FY27Q2"], "Verified", ""),
  "fxh_bs": ("人民幣兌港元（1 港元折合人民幣，2026-09-30；可交換債面額換算用）", 0.85842, "人民幣/港元", "2026-09-30", "公司公告便利換算匯率（中國人民銀行 2026-09-30 中間價）", SRC["FY27Q2"], "Verified", ""),
  "eq_list": ("上市股權證券", 170246, "百萬人民幣", "2026-09-30", "期中報告附註 7；以公允價值計量", SRC["int27"], "Verified", ""),
  "eq_priv": ("非上市股權投資", 154667, "百萬人民幣", "2026-09-30", "期中報告附註 7；多以計量替代法", SRC["int27"], "Verified", ""),
  "eq_debt": ("債權投資（貸款與可轉換／可交換債等）", 11444, "百萬人民幣", "2026-09-30", "期中報告附註 7；其餘 133,973 為其他財務投資（質押 4,000、未受限 129,973），未受限部分已含在公司定義的流動投資", SRC["int27"], "Verified", ""),
  "opt_out": ("未行使購股權（2026-11-30）", 27.424, "百萬股", "2026-11-30", "港交所月報表；與期中報告 2026-09-30 的 27,424,000 股相同", SRC["mr1130"], "Verified", ""),
  "rsu_out": ("未歸屬受限制股份單位（2026-11-30）", 193.600, "百萬股", "2026-11-30", "港交所月報表：82.753＋110.846；期中報告 2026-09-30 為 206.403（2014 計劃 91.289＋2024 計劃 115.114）", SRC["mr1130"], "Verified", ""),
  "nci": ("非控制性權益", 56101, "百萬人民幣", "2026-09-30", "合併資產負債表", SRC["FY27Q2"], "Verified", ""),
  "mezz": ("夾層權益", 7643, "百萬人民幣", "2026-09-30", "子公司可贖回權益；視同非控制性權益扣除", SRC["FY27Q2"], "Verified", ""),
  "ppe": ("物業及設備淨額", 338907, "百萬人民幣", "2026-09-30", "2026-03-31 為 282,699", SRC["FY27Q2"], "Verified", ""),
  "capex_h1": ("FY27 上半年資本支出（公告總額）", 118155, "百萬人民幣", "FY27 上半年", "FY26 上半年 70,177；FY27Q2 單季 50,477、FY27Q1 67,678", SRC["FY27Q2"], "Verified", ""),
  "dps": ("每股股利：FY2026 年度常規股利（美元）", 0.13125, "美元", "FY2026", "每 ADS 1.05 美元；總額約 25 億美元；FY2025 另有一次性特別股利每股 0.11875 美元", SRC["FY26Q4"], "Verified", ""),
  "ai_rev_q2": ("FY27Q2 AI 相關產品收入", 17918, "百萬人民幣", "FY27Q2", "連續第 13 季三位數年增；財務長稱年化 71.7 十億", SRC["FY27Q2"], "Interested-party", "公司自揭 KPI；口徑公司自訂"),
  "cloud_ext_g": ("FY27Q2 AI 雲對外客戶收入年增", 0.64, "比例", "FY27Q2", "對外經常性收入年增 67%；對外 47、經常性 37、算力設備方案 10、對內 14 十億（十億元捨入）", SRC["FY27Q2"], "Interested-party", "公司自揭 KPI"),
  "cl_ext_q2": ("FY27Q2 AI 雲對外客戶收入", 47000, "百萬人民幣", "FY27Q2", "公司以十億元捨入揭露（對外 47、對內 14 十億）", SRC["FY27Q2"], "Interested-party", "公司自揭 KPI"),
  "cl_int_q2": ("FY27Q2 AI 雲對內（集團內）收入", 14000, "百萬人民幣", "FY27Q2", "公司以十億元捨入揭露", SRC["FY27Q2"], "Interested-party", "公司自揭 KPI"),
  "cl_tgt30": ("管理層：2030 年對外雲收入目標", 100, "十億美元", "2030", "電話會議：2030 年對外雲收入 1,000 億美元、利潤率 20% 以上", SRC["call"], "Interested-party", "管理層目標"),
  "g_cloud_guide": ("管理層：明年雲收入成長目標", 0.375, "比例", "2027", "電話會議：明年雲收入成長目標 30%–45%；2028 曆年回到 50% 以上；2030 年對外雲收入 1,000 億美元、利潤率 20% 以上（維持）", SRC["call"], "Interested-party", "管理層說法；目標"),
  "qc_guide": ("管理層：即時零售虧損路徑", 0, "—", "FY2028–FY2029", "電話會議：明年虧損減半、FY2029 即時零售轉盈；12 月季虧損續收斂", SRC["call"], "Interested-party", "管理層說法；無數值"),
  "fcf_guide": ("管理層：自由現金流轉正時點", 0, "—", "2028 下半年", "電話會議：2028 年下半年整體現金流轉正；投資高峰在 2027 上半年至 2028 年", SRC["call"], "Interested-party", "管理層說法"),
  "capex_plan": ("三年 AI 與雲基礎設施投資計畫（2025 年 2 月公布）", 380000, "百萬人民幣", "2025–2027", "2026-05-13：公司稱將超過 380 十億；2026-08 媒體報導可能提高到 480 十億（未經公司證實）", SRC["capex_std"], "Interested-party", "公司說法與媒體轉述"),
  "eu_fine": ("歐盟數位服務法罰款準備", 550, "百萬歐元", "FY27Q1", "計入一般及行政費用（一次性）", SRC["FY27Q2"], "Verified", ""),
  "beta_ss": ("β（StockAnalysis，5 年，ADS）", 0.43, "倍", "2026-12-09", "頁面更新日 2026-12-09；第二來源未取得", SRC["beta"], "Verified", ""),
  "rf": ("無風險利率（中國 10 年期國債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）", PXRF["tag"], PXRF.get("note") or "非官方收盤"),
  "cons_tp": ("共識目標價（每 ADS，美元）", 157.63, "美元", "2026-11-24", "StockAnalysis：40 位分析師平均（中位 160.29、低 78.04、高 205.37）；換算每股港元＝÷8 x 美元兌港元", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev27": ("共識 FY2027 營收", 1110000, "百萬人民幣", "2026-11-24", "StockAnalysis：平均 1.11 兆（頁面捨入）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_eps27": ("共識 FY2027 EPS（每 ADS，人民幣，非 GAAP）", 42.48, "人民幣", "2026-11-24", "StockAnalysis：平均 42.48（低 37.54、高 46.56）", SRC["cons"], "Interested-party", "賣方預估；非 GAAP"),
}
NOTFOUND = ["新分部口徑下 FY2026 第三、四季（2025-12、2026-03 季）的分部營收與 EBITA（公司只重編前一年同季）",
            "即時零售（淘寶閃購）單獨的經營虧損金額", "雲業務的資本支出與折舊占集團比例", "AI 相關產品收入的毛利與推論成本", "千問 App 使用者與 token 用量",
            "租賃負債金額（業績公告未單列）", "財報後 FY2028 共識（付費頁）", "第二個股價來源", "中國 10 年期國債官方收盤值"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc=""):
        rows.append([metric, val, unit, period, basis, src, RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            der = QDERIV.get((k, q))
            add(QLAB[k], v, "百萬人民幣", q, (der + "；" if der else "") + QBASIS.get(k, "US GAAP 合併"), "阿里巴巴業績公告 " + q + "（" + SRC_Q[q] + "）",
                "Derived" if der else ("Interested-party" if k in ("ebita", "fcf") else "Verified"), "公司非 GAAP 口徑" if k in ("ebita", "fcf") else "")
    for k, vals in SEG.items():
        for q, v in zip(SQS, vals):
            src = SRC["FY27Q1"] if q in ("FY26Q1", "FY27Q1") else SRC["FY27Q2"]
            add(SEGLAB[k], v, "百萬人民幣", q, "新分部口徑（FY27Q1 起實施，前一年同季為公司重編）", "阿里巴巴業績公告（" + src + "）", "Verified")
    for k, (lab, vals) in YDATA.items():
        for y, v, u in zip(YYR, vals, YSRCU):
            add(lab, v, "百萬人民幣", y, "US GAAP 合併", "阿里巴巴年度業績公告（" + u + "）", "Verified")
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_alibaba.csv")
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_alibaba.csv", len(rows), "列")
