#!/usr/bin/env python3
"""Spotify Technology（NYSE SPOT）事實總帳：build_spotify.py 匯入本檔的季度序列、分部序列、用戶指標、年度序列與 SINGLE；單獨執行時寫出 data/facts_spotify.csv。
金額百萬歐元（IFRS），會計年度＝曆年（FY2026＝2026-01-01～2026-12-31）。股數百萬股。擷取日 2026-12-21。
原文：SEC EDGAR 6-K 附件 99.1（股東更新，含財務報表）、6-K 期中財務報告（IFRS 附註、分部）、20-F（FY2024、FY2025），網址見 SRC。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
分部口徑：公司自 2026-01-01 起把部分營收活動由 Ad-Supported 移到 Premium，並重編 2023 年起各期；本檔 Q1'25–Q3'26 分部數字取重編後（2026 年各季文件），
Q4'24、FY2023–FY2024 分部數字與 Q4'25 分部成本只有重編前口徑（20-F），逐列標示。重編只搬移約 7–15 百萬歐元／季，合併數字不變。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-12-21"
_DATA = os.path.join(HERE, "..", "data")
ROOT = os.path.dirname(os.path.dirname(HERE))
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
# SPOT 收盤：讀每週換價檔 data/px/closes_<日>.csv 的 SPOT 列；沒有時讀本批收盤檔（Yahoo）。匯率 EURUSD 同理。建置時讀檔、不寫死。
CLOSES_EXTRA = "markets/invest_map/data/closes_extra_20261221_b2.csv"


def _extra(sym):
    rows = [r for r in csv.DictReader(open(os.path.join(ROOT, CLOSES_EXTRA), encoding="utf-8-sig")) if r["symbol"] == sym]
    last = max(rows, key=lambda r: r["date"])
    return round(float(last["close"]), 6), last["date"]


try:
    _w = PX.close("SPOT")
    PXC = {"close": _w["close"], "date": _w["date"], "source": f"software_ai/data/px/closes_{PX.DATE}.csv（{_w['source'][:60]}）"}
    PXFILE = f"software_ai/data/px/closes_{PX.DATE}.csv"
except KeyError:
    _c, _d = _extra("SPOT")
    PXC = {"close": _c, "date": _d, "source": f"{CLOSES_EXTRA}（Yahoo Finance 日線收盤 SPOT，未還原股利）"}
    PXFILE = CLOSES_EXTRA
try:
    _f = PX.fx("EURUSD")
    FXC = {"rate": _f["rate"], "date": _f["date"], "source": f"software_ai/data/px/closes_{PX.DATE}.csv FX_EURUSD 列（Yahoo EURUSD=X）"}
except KeyError:
    _c, _d = _extra("EURUSD=X")
    FXC = {"rate": _c, "date": _d, "source": f"{CLOSES_EXTRA} EURUSD=X 列（Yahoo）"}
PXDATE = datetime.date.fromisoformat(PXC["date"])
assert FXC["date"] == PXC["date"], "匯率日與現價日不一致"
# 折現率幣別一致（2026-12-21 獨立核對後改）：現金流為歐元，rf 改用德國 10 年期（比照 Publicis 以歐元區公債為 rf）。
# 共用檔 market_params 的 DE 為 2026-12-02 讀數 3.31%，與現價日不同；本模型改取 2026-12-18 讀數，只寫在本模型 data/inputs/in.csv（不改共用檔）。
PXRF = {"value": 0.0318, "date": "2026-12-18", "tag": "Verified",
        "source": "Trading Economics 德國 10 年期公債頁（敘述句「eased to 3.18% on December 18, 2026」）https://tradingeconomics.com/germany/government-bond-yield ，2026-12-21 擷取",
        "second_source": "Deutsche Bundesbank《Prices and yields of listed Federal securities》2026-12 日表：2026-12-17 剩餘 10 年 0 月的 4.000% Bund（2037-01-04 到期）殖利率 3.19%（12-18 表頭有、列尚未刊出）"}
PXRF_US = {"value": 0.0498, "date": "2026-12-18", "tag": "Verified",
           "source": "美國財政部 Daily Treasury Par Yield Curve Rates（home.treasury.gov，10 Yr 欄）2026-12-18＝4.98%（初版工作單指定值；同批 ADP、Autodesk 等模型同值；本容器連不到該站，未自行核對）"}
PXRF_DE_SHARED = PX.rf("DE")
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, "spotify.json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
_PSF = f"peer_ps_{PX.DATE}_spotify.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"]["spotify"]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"NFLX": ("Netflix（NFLX）", "US GAAP（美元）", "訂閱制串流媒體（影音）＋廣告層"), "DIS": ("Disney（DIS）", "US GAAP（美元；會計年度 10 月制）", "串流與內容 IP"),
          "GOOGL": ("Alphabet（GOOGL；YouTube Music）", "US GAAP（美元）", "音樂串流直接競爭者與影音廣告"), "META": ("Meta（META）", "US GAAP（美元）", "注意力、短影音與 AI 內容")}
_PROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, "spotify.csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"]["spotify"]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _PROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

E = "https://www.sec.gov/Archives/edgar/data/1639920/"
SRC = {
    "Q326": E + "000114036126040435/ef20084028_ex99-1.htm", "Q226": E + "000114036126031044/ef20078867_ex99-1.htm", "Q126": E + "000114036126017211/ef20071303_ex99-1.htm",
    "Q425": E + "000114036126004482/ef20065075_ex99-1.htm", "Q424": E + "000114036125002936/ef20042791_ex99-1.htm",
    "IR326": E + "000162828026066889/spot-20260930x6xk.htm", "IR226": E + "000162828026052543/spot-20260630x6xk.htm", "IR126": E + "000162828026027951/spot-20260331x6xk.htm",
    "IR325": E + "000162828025048927/spot-20250930x6xk.htm", "20F25": E + "000162828026006874/ck0001639920-20251231.htm", "20F24": E + "000163992025000003/ck0001639920-20241231.htm",
    "K1209": E + "000114036126047437/ef20087389_6k.htm",
    "beta": "https://stockanalysis.com/stocks/spot/statistics/", "cons": "https://stockanalysis.com/stocks/spot/forecast/",
    "ratios": "https://stockanalysis.com/stocks/spot/financials/ratios/?period=quarterly",
    "aispam": "https://www.musicbusinessworldwide.com/spotify-has-deleted-75m-spammy-tracks-as-it-unveils-new-ai-music-policies/",
}
QS = ["Q4'24", "Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26"]
QEND = ["2024-12", "2025-03", "2025-06", "2025-09", "2025-12", "2026-03", "2026-06", "2026-09"]
# 各季取下一年同季（或本季）股東更新的三個月欄：Q4'24、Q4'25 取 Q4'25 更新；Q1'25 取 Q1'26；Q2'25 取 Q2'26；Q3'25 取 Q3'26
SRC_Q = {"Q4'24": SRC["Q425"], "Q1'25": SRC["Q126"], "Q2'25": SRC["Q226"], "Q3'25": SRC["Q326"], "Q4'25": SRC["Q425"], "Q1'26": SRC["Q126"], "Q2'26": SRC["Q226"], "Q3'26": SRC["Q326"]}
QDATA = {  # 百萬歐元（合併損益表、現金流量表；費用與現金流出寫正值）
    "rev":   [4242, 4190, 4193, 4272, 4531, 4533, 4777, 4969],
    "cor":   [2874, 2864, 2873, 2921, 3032, 3038, 3181, 3330],
    "rd":    [376, 379, 415, 309, 290, 331, 403, 417],
    "sm":    [393, 314, 364, 349, 399, 342, 390, 406],
    "ga":    [122, 124, 135, 111, 109, 107, 148, 144],
    "oi":    [477, 509, 406, 582, 701, 715, 655, 672],
    "finc":  [127, 71, 89, 262, 349, 248, 86, 62],
    "fcost": [105, 252, 447, 17, 29, 26, 21, 29],
    "pbt":   [499, 328, 48, 827, 1021, 937, 720, 705],
    "tax":   [132, 103, 134, -72, -153, 216, 175, 187],
    "ni":    [367, 225, -86, 899, 1174, 721, 545, 518],
    "dep":   [21, 20, 20, 19, 20, 20, 24, 27],
    "amz":   [9, 7, 6, 5, 5, 6, 5, 6],
    "sbc":   [54, 42, 73, 75, 57, 56, 86, 87],
    "ocf":   [883, 539, 709, 829, 856, 836, 816, 740],
    "capex": [6, 6, 10, 23, 22, 5, 20, 6],
    "lease": [12, 22, 22, 15, 14, 20, 16, 20],
    "buyb":  [0, 0, 0, 58, 381, 306, 232, 313],
    "dil":   [209.012505, 210.243478, 205.426999, 213.789735, 212.493318, 209.280449, 208.858469, 208.578748],
}
QLAB = {"rev": "營收", "cor": "營收成本（含音樂版稅、播客與有聲書內容、交付成本）", "rd": "研究及開發費用", "sm": "銷售及行銷費用", "ga": "一般及行政費用",
        "oi": "營業利益（IFRS）", "finc": "財務收入（含利息、匯兌與可交換票據公允價值變動）", "fcost": "財務成本（正值；含 Q1'25–Q2'25 可交換票據公允價值損失）", "pbt": "稅前利益",
        "tax": "所得稅（負值＝利益）", "ni": "淨利", "dep": "物業設備與使用權資產折舊", "amz": "無形資產攤銷", "sbc": "股份基礎薪酬",
        "ocf": "營業活動現金流量淨額", "capex": "購置物業及設備", "lease": "租賃負債付款（籌資活動）", "buyb": "買回普通股（現金）", "dil": "稀釋加權股數（百萬股）"}
QBASIS = {"dil": "股東更新損益表稀釋加權平均股數；Q2'25 為淨損，稀釋＝基本", "lease": "IFRS 16：租賃本金付款列籌資活動，所以股權橋扣租賃負債"}

# 分部（百萬歐元）：Premium、Ad-Supported 營收與營收成本；Q1'25–Q3'26 為重編後口徑，Q4'24 與 Q4'25 成本為重編前口徑
SQS = QS
SEG = {
    "prem":    [3705, 3783, 3753, 3835, 4020, 4148, 4331, 4487],
    "ads":     [537, 407, 440, 437, 511, 385, 446, 482],
    "c_prem":  [2418, 2514, 2509, 2561, 2615, 2703, 2820, 2938],
    "c_ads":   [456, 350, 364, 360, 417, 335, 361, 392],
}
SEGLAB = {"prem": "Premium（訂閱）營收", "ads": "Ad-Supported（廣告）營收", "c_prem": "Premium 營收成本", "c_ads": "Ad-Supported 營收成本"}
SEG_BASIS = {0: "重編前口徑（Q4'24；FY2024 20-F 減 9M'24 期中報告）", 4: "營收為重編後（Q3'26 股東更新財務摘要）；成本為重編前（FY2025 20-F 減 9M'25 期中報告）"}
SEG_SRC = {"Q4'24": SRC["20F24"], "Q1'25": SRC["IR126"], "Q2'25": SRC["IR226"], "Q3'25": SRC["IR326"], "Q4'25": SRC["Q326"] + "；" + SRC["20F25"],
           "Q1'26": SRC["IR126"], "Q2'26": SRC["IR226"], "Q3'26": SRC["IR326"]}
# 第四季季節性用的重編前口徑（Q3'25、Q4'25 同一口徑）：(Premium 營收, Premium 成本, Ad 營收, Ad 成本)
OLD_Q325 = (3826, 2557, 446, 364)
OLD_Q425 = (4013, 2615, 518, 417)
# 用戶指標（百萬；期末）：2023-12 及 Q4'24～Q3'26
KQ = ["Q4'23"] + QS
KPI = {
    "mau":   [602, 675, 678, 696, 713, 751, 761, 777, 788],
    "subs":  [236, 263, 268, 276, 281, 290, 293, 300, 306],
    "admau": [379, 425, 423, 433, 446, 476, 483, 494, 499],
}
KLAB = {"mau": "每月活躍用戶 MAU（期末）", "subs": "Premium 訂閱數（期末）", "admau": "廣告支持 MAU（期末）"}
ARPU_REP = {"Q4'24": 4.85, "Q4'25": 4.70, "Q1'26": 4.76, "Q2'26": 4.89, "Q3'26": 4.95}   # 公司揭露 Premium ARPU（歐元／月）

YYR = ["FY2023", "FY2024", "FY2025"]
YSRC = [SRC["Q424"], SRC["Q425"], SRC["Q425"]]
YDATA = {
    "y_rev": ("營收", [13247, 15673, 17186]),
    "y_cor": ("營收成本", [9850, 10949, 11690]),
    "y_rd": ("研究及開發費用", [1725, 1486, 1393]),
    "y_sm": ("銷售及行銷費用", [1533, 1392, 1426]),
    "y_ga": ("一般及行政費用", [585, 481, 479]),
    "y_oi": ("營業利益（損失）", [-446, 1365, 2198]),
    "y_finc": ("財務收入", [161, 328, 292]),
    "y_fcost": ("財務成本（正值）", [220, 352, 266]),
    "y_pbt": ("稅前利益（損失）", [-505, 1341, 2224]),
    "y_tax": ("所得稅", [27, 203, 12]),
    "y_ni": ("淨利（損失）", [-532, 1138, 2212]),
    "y_dep": ("物業設備與使用權資產折舊", [110, 85, 79]),
    "y_amz": ("無形資產攤銷", [48, 36, 23]),
    "y_sbc": ("股份基礎薪酬", [321, 267, 247]),
    "y_ocf": ("營業活動現金流量淨額", [680, 2301, 2933]),
    "y_capex": ("購置物業及設備", [6, 17, 61]),
    "y_prem": ("Premium 營收（重編前口徑，20-F）", [11566, 13819, 15350]),
    "y_ads": ("Ad-Supported 營收（重編前口徑，20-F）", [1681, 1854, 1836]),
    "y_cprem": ("Premium 營收成本（重編前口徑，20-F）", [8231, 9324, 10184]),
    "y_cads": ("Ad-Supported 營收成本（重編前口徑，20-F）", [1619, 1625, 1506]),
}
YSRC_K = {"y_prem": SRC["20F25"], "y_ads": SRC["20F25"], "y_cprem": SRC["20F25"], "y_cads": SRC["20F25"]}

SQ3 = SRC["IR326"]
SINGLE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（SPOT 收盤，美元）", PXC["close"], "美元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）", PXC["source"], "Verified", ""),
  "fx": ("匯率 EURUSD（每 1 歐元的美元）", FXC["rate"], "美元／歐元", FXC["date"], "收盤（Yahoo EURUSD=X）；歐元每股價值以此換成美元", FXC["source"], "Verified", ""),
  "sh_iss": ("已發行普通股（2026-09-30）", 210.741268, "百萬股", "2026-09-30", "期中報告附註：210,741,268 股已發行", SQ3, "Verified", ""),
  "sh_trs": ("庫藏股（2026-09-30）", 5.215814, "百萬股", "2026-09-30", "期中報告附註：5,215,814 股", SQ3, "Verified", ""),
  "opt_n": ("流通在外選擇權（2026-09-30）", 3.972740, "百萬股", "2026-09-30", "加權平均履約價 270.69（美元）；可行使 2.59 百萬", SQ3, "Verified", ""),
  "opt_k": ("選擇權加權平均履約價", 270.69, "美元", "2026-09-30", "期中報告附註（以美元計價）", SQ3, "Verified", ""),
  "rsu_n": ("流通在外限制型股票單位（2026-09-30）", 1.256923, "百萬股", "2026-09-30", "期中報告附註", SQ3, "Verified", ""),
  "cash": ("現金及約當現金", 6032, "百萬歐元", "2026-09-30", "期中合併財務狀況表", SRC["Q326"], "Verified", ""),
  "sti": ("短期投資", 3856, "百萬歐元", "2026-09-30", "同上", SRC["Q326"], "Verified", ""),
  "lti_tme": ("長期投資：騰訊音樂（TME）約 9% 股權（公允價值）", 990, "百萬歐元", "2026-09-30", "以紐約證交所 ADS 價格計；2025 年底 2,111；屬非營運資產", SQ3, "Verified", ""),
  "lti_oth": ("長期投資：其他（主要為 DistroKid）", 76, "百萬歐元", "2026-09-30", "第三級公允價值；長期投資合計 1,066", SQ3, "Verified", ""),
  "lease_l": ("租賃負債合計（2026-09-30）", 452, "百萬歐元", "2026-09-30", "期中報告附註 7 租賃負債餘額（非流動 391＋流動部分）", SQ3, "Verified", ""),
  "exch": ("可交換票據（2026-09-30）", 0, "百萬歐元", "2026-09-30", "2026 年 3 月到期，Q1'26 償還 1,304；期末無有息借款", SRC["Q326"], "Verified", ""),
  "def_rev": ("遞延營收", 794, "百萬歐元", "2026-09-30", "期中合併財務狀況表", SRC["Q326"], "Verified", ""),
  "g_q4rev": ("Q4'26 營收指引", 5200, "百萬歐元", "Q4'26", "Q3'26 股東更新 Outlook：約 52 億歐元（含約 230bp 匯率順風）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4gm": ("Q4'26 毛利率指引", 0.338, "比例", "Q4'26", "Q3'26 股東更新 Outlook", SRC["Q326"], "Interested-party", "公司指引"),
  "tg_g": ("公司 2030 目標：營收年複合成長", 0.15, "比例", "到 2030 年", "公司說 mid-teens（以 15% 表示）；固定匯率，起算年未寫", "https://newsroom.spotify.com/2026-05-21/investor-day-recap/", "Interested-party", "公司目標"),
  "tg_om": ("公司 2030 目標：營業利益率", 0.20, "比例", "2030 年", "高於 20%", "https://newsroom.spotify.com/2026-05-21/investor-day-recap/", "Interested-party", "公司目標"),
  "tg_gm": ("公司 2030 目標：毛利率", 0.35, "比例", "2030 年", "35%–40%，取下緣", "https://newsroom.spotify.com/2026-05-21/investor-day-recap/", "Interested-party", "公司目標"),
  "g_q4oi": ("Q4'26 營業利益指引", 820, "百萬歐元", "Q4'26", "Q3'26 股東更新 Outlook（含社會負擔 6 百萬；不含 12 月宣布的裁員費用）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4subs": ("Q4'26 Premium 訂閱數指引", 316, "百萬", "Q4'26", "Q3'26 股東更新 Outlook（季增約 10 百萬）", SRC["Q326"], "Interested-party", "公司指引"),
  "g_q4mau": ("Q4'26 MAU 指引", 818, "百萬", "Q4'26", "Q3'26 股東更新 Outlook（季增約 30 百萬）", SRC["Q326"], "Interested-party", "公司指引"),
  "restr": ("Q4'26 裁員費用（約 400 人、約 5%）", 42.5, "百萬歐元", "Q4'26", "6-K 2026-12-09：約 40–45 百萬歐元，取中點；2027 年可能再影響約 250 個職位（成本未定）", SRC["K1209"], "Interested-party", "公司估計"),
  "roy_usd": ("2025 年支付給音樂產業的金額（公司說法「超過 110 億美元」）", 11000, "百萬美元", "FY2025", "Q4'25 股東更新：史上最大單年支付，獨立藝人與廠牌約占一半", SRC["Q425"], "Interested-party", "公司自述；只給下限，含 Premium 與廣告兩個分部"),
  "dj_users": ("AI DJ 累計使用的 Premium 用戶（約 1 億）", 100, "百萬", "Q2'26", "Q2'26 股東更新：2023 年上線以來近 1 億 Premium 用戶使用；另有 Prompted Playlist（2026 年擴到美加）、Taste Profile、Muse AI 代理整合", SRC["Q226"], "Interested-party", "公司說法"),
  "ai_spam": ("移除的「垃圾」曲目（含 AI 大量上傳）", 75, "百萬首", "2025-09", "公司公布 AI 音樂政策（冒名、垃圾過濾、AI 揭露）時稱過去 12 個月移除逾 7,500 萬首", SRC["aispam"], "Interested-party", "媒體轉述公司說法"),
  "ai_opx": ("營業費用成長主因含雲端與 AI 支出", 0.19, "比例", "Q3'26", "Q3'26 股東更新：排除匯率與社會負擔後營業費用年增 19%，主因行銷與雲端、AI 支出", SRC["Q326"], "Interested-party", "公司說法"),
  "buyb_ytd": ("2026 年至 10 月 21 日買回金額", 1100, "百萬美元", "2026-10-21", "Q3'26 股東更新：已完全抵銷員工股權稀釋；2025-08 恢復買回以來約 3 百萬股", SRC["Q326"], "Verified", ""),
  "beta_ss": ("β（StockAnalysis，5 年）", 1.46, "倍", "2026-11-20", "統計頁 Beta (5Y)（頁面快照 2026-11-20）；第二來源 Yahoo Finance「Beta (5Y monthly) 1.44」（2026-12-21 擷取，頁面未標日期），差 0.02，維持 1.46", SRC["beta"], "Verified", ""),
  "rf": ("無風險利率（德國 10 年期公債；歐元現金流）", PXRF["value"], "比例", PXRF["date"], f"殖利率；第二來源 {PXRF['second_source']}；共用檔 market_params 的 DE 為 {PXRF_DE_SHARED['value']:.2%}（{PXRF_DE_SHARED['date']}）", PXRF["source"], PXRF["tag"], ""),
  "rf_us": ("美國 10 年期公債（只用於敏感度「美國 rf 版本」）", PXRF_US["value"], "比例", PXRF_US["date"], "初版基準；現金流為歐元，改為敏感度案", PXRF_US["source"], PXRF_US["tag"], ""),
  "cons_tp": ("共識目標價（美元）", 639.25, "美元", "2026-11-13", "StockAnalysis：41 位分析師平均 639.25（中位 648.85、低 453.19、高 740.14），共識評等 Buy；頁面更新 2026-11-09", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev26": ("共識 FY2026 營收", 19510, "百萬歐元", "2026-11-09", "StockAnalysis Revenue This Year 19.51B（歐元）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev27": ("共識 FY2027 營收", 22420, "百萬歐元", "2026-11-09", "StockAnalysis Revenue Next Year 22.42B（+14.92%）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_oi26": ("共識 FY2026 營業利益", 2850, "百萬歐元", "2026-11-09", "StockAnalysis 年度預估表", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_eps27": ("共識 FY2027 EPS（歐元）", 15.24, "歐元", "2026-11-09", "StockAnalysis 摘要框（非 IFRS 口徑）", SRC["cons"], "Interested-party", "賣方預估"),
  # 同業前瞻營收年增（PSG 成長比的分母；StockAnalysis forecast 頁共識；與 Netflix v0.1 同一批擷取，2026-12-21）
  "pfg_nflx": ("同業前瞻營收年增：Netflix FY2027E（曆年）", 0.1059, "比例", "FY2027E", "Revenue Next Year 56.54B（FY2026E 51.13B）；頁面更新 2026-12-11；取自 software_ai/netflix/facts_netflix.py cons_g27", "https://stockanalysis.com/stocks/nflx/forecast/", "Interested-party", "賣方預估"),
  "pfg_dis27": ("同業前瞻營收年增：Disney FY2027E（2026-10～2027-09）", 0.0469, "比例", "FY2027E", "Revenue This Year 107.14B（FY2026 102.34B）；頁面更新 2026-12-16；取自 facts_netflix.py", "https://stockanalysis.com/stocks/dis/forecast/", "Interested-party", "賣方預估"),
  "pfg_dis28": ("同業前瞻營收年增：Disney FY2028E（2027-10～2028-09）", 0.0440, "比例", "FY2028E", "Revenue Next Year 111.85B；頁面更新 2026-12-16；取自 facts_netflix.py", "https://stockanalysis.com/stocks/dis/forecast/", "Interested-party", "賣方預估"),
  "pfg_googl": ("同業前瞻營收年增：Alphabet FY2027E（曆年）", 0.2776, "比例", "FY2027E", "Revenue Next Year 638.31B（FY2026E 499.62B）；頁面更新 2026-12-16；取自 facts_netflix.py", "https://stockanalysis.com/stocks/googl/forecast/", "Interested-party", "賣方預估"),
  "pfg_meta": ("同業前瞻營收年增：Meta FY2027E（曆年）", 0.2196, "比例", "FY2027E", "Revenue Next Year 313.32B（FY2026E 256.91B）；頁面更新 2026-12-11；取自 facts_netflix.py", "https://stockanalysis.com/stocks/meta/forecast/", "Interested-party", "賣方預估"),
  "mcap_hi": ("市值 2025-06-30（季末，美元）", 157348, "百萬美元", "2025-06-30", "StockAnalysis 季度比率頁：P/S 8.07；2026-09-30 降到 100,198、P/S 4.69（data/relmult_hist/raw/SPOT.txt）", SRC["ratios"], "Verified", ""),
  "mcap_q3": ("市值 2026-09-30（季末，美元）", 100198, "百萬美元", "2026-09-30", "同上；P/S 4.69", SRC["ratios"], "Verified", ""),
}
NOTFOUND = ["音樂版稅金額（公司只給「支付超過 110 億美元」的說法，未揭露占營收比例與分部）", "AI 生成曲目的播放占比與其版稅費率",
            "Q4'24 與 FY2023–FY2024 重編後分部數字（只有圖表，無數字）、Q4'25 重編後分部成本", "各地區營收、訂閱數與 ARPU（公司只揭露美國營收與各區 MAU 圖表）",
            "FY2027–FY2028 共識明細（付費頁）", "第二個股價來源", "美國財政部網站（本容器連不到；美國 rf 4.98% 為初版工作單指定值，只用於敏感度）"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc=""):
        rows.append([metric, val, unit, period, basis, src, RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            add(QLAB[k], v, "百萬股" if k == "dil" else "百萬歐元", q, QBASIS.get(k, "IFRS 合併"), "Spotify 股東更新 " + q + "（" + SRC_Q[q] + "）", "Verified")
    for k, vals in SEG.items():
        for i, (q, v) in enumerate(zip(SQS, vals)):
            b = SEG_BASIS.get(i, "重編後口徑（2026 年各季期中報告分部附註）")
            if i == 4 and k in ("prem", "ads"): b = "重編後（Q3'26 股東更新財務摘要）"
            if i == 4 and k in ("c_prem", "c_ads"): b = "重編前（FY2025 20-F 減 9M'25 期中報告）"
            add(SEGLAB[k], v, "百萬歐元", q, b, "Spotify（" + SEG_SRC[q] + "）", "Verified")
    for lab, vals in (("重編前 Q3'25", OLD_Q325), ("重編前 Q4'25", OLD_Q425)):
        for nm, v in zip(("Premium 營收", "Premium 營收成本", "Ad-Supported 營收", "Ad-Supported 營收成本"), vals):
            add(nm + "（" + lab + "）", v, "百萬歐元", lab, "重編前口徑；只用於 Q4'26 季節性", "Spotify（" + SRC["IR325"] + "；" + SRC["20F25"] + "）", "Verified")
    for k, vals in KPI.items():
        for q, v in zip(KQ, vals):
            add(KLAB[k], v, "百萬", q, "公司揭露（期末）", "Spotify 股東更新（" + (SRC["Q424"] if q == "Q4'23" else SRC_Q[q]) + "）", "Verified")
    for q, v in ARPU_REP.items():
        add("Premium ARPU（公司揭露）", v, "歐元／月", q, "重編前口徑" if q in ("Q4'24", "Q4'25") else "重編後口徑", "Spotify 股東更新（" + SRC_Q[q] + "）", "Verified")
    for k, (lab, vals) in YDATA.items():
        for y, v, u in zip(YYR, vals, YSRC):
            add(lab, v, "百萬歐元", y, "IFRS 合併", "Spotify（" + YSRC_K.get(k, u) + "）", "Verified")
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_spotify.csv")
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_spotify.csv", len(rows), "列")
