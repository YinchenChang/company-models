#!/usr/bin/env python3
"""騰訊控股（港交所 0700）事實總帳：build_tencent.py 匯入本檔的 Q 序列、年度序列與 SINGLE；單獨執行時寫出 data/facts_tencent.csv。
金額百萬人民幣（IFRS，會計年度＝曆年），每股單位人民幣（股價與股利另註港元），股數百萬股，使用者數百萬。擷取日 2026-12-15。
標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
原文取得方式：tencent.com 與 static.www.tencent.com 在本工作環境的網路設定下無法連線，財報原文改讀 PR Newswire 發布、各媒體逐字轉載的新聞稿頁面
（網址見 SRC；新聞稿為公司發布之法定業績公告的新聞稿版本）。季度新聞稿未列的科目（例如部分年度子分部）標「未找到」，不由記憶補。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-12-15"
RET_MKT = "2026-12-15"   # 市場輸入（現價、匯率、rf、同業 P/S、相對倍數）的讀取日
# 全批統一市場輸入（工作單 G14）：現價、匯率、rf 讀 data/px、data/market_params；同業 P/S 與相對倍數讀 data/relmult_hist/out。不寫死。
_DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC = PX.close("TENCENT")
PXUSDHKD = PX.fx("USDHKD")
PXUSDCNY = PX.fx("USDCNY")
PXRF = PX.rf("CN")
PXDATE = datetime.date.fromisoformat(PXC["date"])
FXH = PXUSDHKD["rate"] / PXUSDCNY["rate"]      # 1 人民幣折合港元（兩個美元匯率交叉）
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, "tencent.json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
RM_FILE = "software_ai/data/relmult_hist/out/tencent.json"
_PSF = f"peer_ps_{PX.DATE}_tencent.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"]["tencent"]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"META": ("Meta（META）", "US GAAP（美元，TTM 營收）", "社群與廣告"), "GOOGL": ("Alphabet（GOOGL）", "US GAAP（美元，TTM 營收）", "搜尋、廣告與雲端"),
          "KUAISHOU": ("快手（1024）", "IFRS（港元計價，營收人民幣；P/S 取市值÷TTM 營收）", "中國網路平台"),
          "BIDU": ("百度（BIDU）", "US GAAP／IFRS（ADS 美元計價；P/S 取市值÷TTM 營收）", "中國網路平台"), "WB": ("微博（WB）", "US GAAP（ADS 美元計價；P/S 取市值÷TTM 營收）", "中國網路平台"),
          "NAVER": ("Naver（035420）", "K-IFRS（韓元）", "亞洲網路平台"), "KAKAO": ("Kakao（035720）", "K-IFRS（韓元）", "亞洲網路平台"),
          "NEXON": ("Nexon（3659）", "IFRS（日圓）", "遊戲"), "TTWO": ("Take-Two（TTWO）", "US GAAP（美元，3 月制）", "遊戲")}
_ROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, "tencent.csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"]["tencent"]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _ROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

SRC = {
    "3Q26": "https://www.manilatimes.net/2026/11/18/tmt-newswire/pr-newswire/tencent-announces-2026-third-quarter-results/2473131",
    "3Q26b": "https://finance.yahoo.com/technology/ai/articles/tencent-announces-2026-third-quarter-125900814.html",
    "2Q26": "https://www.thailand-business-news.com/pr-news/tencent-announces-2026-second-quarter-results",
    "1Q26": "https://www.thailand-business-news.com/pr-news/tencent-announces-2026-first-quarter-results",
    "4Q25": "https://www.prnewswire.com/apac/news-releases/tencent-announces-2025-annual-and-fourth-quarter-results-302717280.html",
    "3Q25": "https://www.prnewswire.com/apac/news-releases/tencent-announces-2025-third-quarter-results-302614403.html",
    "2Q25": "https://www.prnewswire.com/apac/news-releases/tencent-announces-2025-second-quarter-results-302528863.html",
    "1Q25": "https://www.prnewswire.com/apac/news-releases/tencent-announces-2025-first-quarter-results-302455231.html",
    "4Q24": "https://www.prnewswire.com/apac/news-releases/tencent-announces-2024-annual-and-fourth-quarter-results-302405688.html",
    "call3Q26": "https://gloom.sh/stocks/0700:hkex/transcripts/q3-2026",
    "shares": "https://www.itiger.com/news/1160761245",
    "dps": "https://www.thestandard.com.hk/finance/article/327053/Tencent-profit-rises-16pc-to-2248b-yuan-in-2025",
    "beta": "https://stockanalysis.com/quote/hkg/0700/statistics/",
    "cons": "https://longbridge.com/news/308546295",
    "cons2": "https://stockanalysis.com/quote/hkg/0700/forecast/",
}
QS = ["4Q24", "1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
# 各季取該季新聞稿，或後一年同季新聞稿的比較欄；4Q25 的費用科目＝FY2025 年度 − 1Q25～3Q25（Derived，見 QDERIV）
SRC_Q = {"4Q24": SRC["4Q25"], "1Q25": SRC["1Q26"], "2Q25": SRC["2Q26"], "3Q25": SRC["3Q26"], "4Q25": SRC["4Q25"], "1Q26": SRC["1Q26"], "2Q26": SRC["2Q26"], "3Q26": SRC["3Q26"]}
N = None
QDATA = {  # 百萬人民幣
    "rev":   [172446, 180022, 184504, 192869, 194371, 196458, 204785, 207336],
    "vas":   [79022, 92133, 91368, 95860, 89920, 96110, 98414, 98326],
    "gdom":  [33200, 42900, 40400, 42800, 38200, 45400, 47300, 47600],   # 本土市場遊戲（新聞稿以十億元、一位小數揭露）
    "gint":  [16000, 16600, 18800, 20800, 21100, 18800, 18600, 18900],   # 國際市場遊戲
    "mkt":   [35004, 31853, 35762, 36242, 41116, 38171, 43565, 43049],
    "fbs":   [56125, 54907, 55536, 58174, 60818, 59885, 60286, 63655],
    "oth":   [2295, 1129, 1838, 2593, 2517, 2292, 2520, 2306],
    "cogs":  [N, 79529, 79491, 84071, 86082, 85193, 86352, 91425],
    "sm":    [N, 7866, 9410, 11468, 12983, 11343, 11869, 12144],
    "ga":    [N, 33664, 31921, 34259, 36283, 33800, 38808, 44077],
    "ogain": [N, -1397, -3578, 483, 1315, 1253, -480, -543],
    "oi":    [51478, 57566, 60104, 63554, 60338, 67375, 67276, 59147],
    "ebitda_x": [63917, 73817, 79467, 80357, 77126, 84167, 85776, 79439],
    "invg":  [N, 1407, 2638, 2820, 3303, 1928, 11184, 10057],
    "int":   [N, 3748, 4121, 4256, 4784, 4025, 4202, 3992],
    "fin":   [N, -3860, -3941, -3756, -3573, -2979, -2979, -3487],
    "eqm":   [N, 4581, 4473, 7854, 6832, 3620, -9993, 4482],
    "pbt":   [N, 63442, 67395, 74728, 71684, 73969, 69690, 74191],
    "tax":   [N, 13717, 11351, 9785, 12595, 14577, 11713, 9052],
    "ni":    [N, 49725, 56044, 64943, 59089, 59392, 57977, 65139],
    "nioi":  [59475, 69320, 69248, 72570, 69518, 75627, 75636, 68073],   # 非 IFRS 營業利益
    "sbc":   [6140, 10100, 7361, 7188, 7210, 6534, 6579, 7115],
    "capex": [36578, 27476, 19107, 12983, 19632, 31936, 52784, 81433],
    "exai":  [N, N, N, N, N, 84400, 86100, 83300],                       # 非 IFRS 營業利益（不含新 AI 產品），新聞稿以十億元、一位小數揭露
}
QDERIV = {   # 由公司揭露推得的格（Derived）：(鍵, 季) → 推導說明
    ("cogs", "4Q25"): "FY2025 營業成本 329,173 − 1Q25～3Q25", ("sm", "4Q25"): "FY2025 41,727 − 1Q25～3Q25", ("ga", "4Q25"): "FY2025 136,127 − 1Q25～3Q25",
    ("ogain", "4Q25"): "FY2025 −3,177 − 1Q25～3Q25", ("int", "4Q25"): "FY2025 16,909 − 1Q25～3Q25", ("fin", "4Q25"): "FY2025 −15,130 − 1Q25～3Q25",
    ("eqm", "4Q25"): "FY2025 23,740 − 1Q25～3Q25", ("pbt", "4Q25"): "FY2025 277,249 − 1Q25～3Q25", ("tax", "4Q25"): "FY2025 −47,448 − 1Q25～3Q25",
    ("invg", "4Q25"): "稅前利益 − 營業利益 − 利息收入 − 財務成本 − 權益法損益", ("ni", "4Q25"): "稅前利益 − 所得稅",
    ("ogain", "1Q25"): "營業利益 − 毛利 ＋ 銷售及市場推廣 ＋ 一般及行政（營業利益＝毛利 − 兩項費用 ＋ 其他收益）", ("ogain", "2Q25"): "新聞稿揭露", ("ni", "1Q25"): "稅前利益 − 所得稅",
}
QLAB = {"rev": "合併營收", "vas": "增值服務營收", "gdom": "本土市場遊戲營收", "gint": "國際市場遊戲營收", "mkt": "營銷服務營收（網絡廣告）", "fbs": "金融科技及企業服務營收（含雲端）",
        "oth": "其他營收", "cogs": "營業成本（收入成本）", "sm": "銷售及市場推廣開支", "ga": "一般及行政開支（含研發）", "ogain": "其他收益（虧損）淨額",
        "oi": "經營盈利（IFRS 營業利益）", "ebitda_x": "EBITDA（公司定義＝營業利益 − 其他收益淨額 ＋ 折舊攤銷）", "invg": "投資收益（虧損）淨額及其他", "int": "利息收入", "fin": "財務成本",
        "eqm": "分佔聯營及合營公司盈利（虧損）", "pbt": "除稅前盈利", "tax": "所得稅開支", "ni": "期內盈利（合計，含非控制性權益）", "nioi": "非 IFRS 經營盈利",
        "sbc": "以股份為基礎的薪酬（非 IFRS 調節項，營業利益層）", "capex": "資本開支（公司 EBITDA 表口徑，應計制）", "exai": "非 IFRS 經營盈利（不含新 AI 產品）"}
QUNIT = {}
QBASIS = {"ebitda_x": "公司自訂非 IFRS 口徑；定義經 4 個季度以『EBITDA − 營業利益 ＋ 其他收益淨額＝折舊攤銷』呈平滑序列核對，定義原文未讀全文",
          "exai": "公司自訂口徑；新 AI 產品＝Hy、元寶、CodeBuddy、WorkBuddy、小微（公司定義）；新聞稿以十億元、一位小數揭露",
          "gdom": "新聞稿以十億元、一位小數揭露（捨入 ±50 百萬）", "gint": "同左", "ni": "合計（含非控制性權益）", "sbc": "非現金費用；公司調節項",
          "capex": "公司 EBITDA 表之資本開支（應計）；現金口徑資本開支付款另見 SINGLE"}

# 年度（FY2023–FY2025）。FY2023、FY2024 取 FY2024 業績新聞稿；FY2025 取 FY2025 業績新聞稿
YYR = ["FY2023", "FY2024", "FY2025"]
YSRC = ["FY2024 業績新聞稿比較欄", "FY2024 業績新聞稿", "FY2025 業績新聞稿"]
YSRCU = [SRC["4Q24"], SRC["4Q24"], SRC["4Q25"]]
YDATA = {
    "y_vas": ("增值服務營收", [298375, 319168, 369281]),
    "y_mkt": ("營銷服務營收", [101482, 121374, 144973]),
    "y_fbs": ("金融科技及企業服務營收", [203763, 211956, 229435]),
    "y_oth": ("其他營收", [5395, 7759, 8077]),
    "y_rev": ("合併營收", [609015, 660257, 751766]),
    "y_cogs": ("營業成本", [315906, 311011, 329173]),
    "y_gp": ("毛利", [293109, 349246, 422593]),
    "y_sm": ("銷售及市場推廣開支", [34211, 36388, 41727]),
    "y_ga": ("一般及行政開支", [103525, 112761, 136127]),
    "y_ogain": ("其他收益（虧損）淨額", [4701, 8002, -3177]),
    "y_oi": ("經營盈利", [160074, 208099, 241562]),
    "y_int": ("利息收入", [13808, 16004, 16909]),
    "y_fin": ("財務成本", [-12268, -11981, -15130]),
    "y_eqm": ("分佔聯營及合營公司盈利", [5800, 25176, 23740]),
    "y_pbt": ("除稅前盈利", [161324, 241485, 277249]),
    "y_tax": ("所得稅開支", [43276, 45018, 47448]),
    "y_att": ("本公司權益持有人應佔盈利", [115216, 194073, 224842]),
    "y_nioi": ("非 IFRS 經營盈利", [191886, 237811, 280656]),
    "y_sbc": ("以股份為基礎的薪酬（調節項）", [22782, 23424, 31859]),
    "y_capex": ("資本開支", [23893, 76760, 79198]),
    "y_ebitda": ("EBITDA（公司定義）", [214381, 256310, 310767]),
}
YSUB = {   # FY2025 增值服務子分部（新聞稿以十億元、一位小數揭露）；FY2023、FY2024 年度子分部未找到
    "y_gdom": ("本土市場遊戲營收", {"FY2025": 164200}), "y_gint": ("國際市場遊戲營收", {"FY2025": 77400}),
}

_PS = PSP
SINGLE_BASE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（收盤，港元）", PXC["close"], "港元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）", f"software_ai/data/px/closes_{PX.DATE}.csv（{PXC['source']}）", "Verified", ""),
  "fxh": ("港元兌人民幣（1 人民幣折合港元）", FXH, "港元/人民幣", PXUSDHKD["date"], f"美元兌港元 {PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {PXUSDCNY['rate']:.4f}（兩者同日 Yahoo Finance 收盤交叉）", f"software_ai/data/px/closes_{PX.DATE}.csv（FX_USDHKD、FX_USDCNY）", "Derived", ""),
  "fxu": ("人民幣兌美元（1 美元折合人民幣）", PXUSDCNY["rate"], "人民幣/US$", PXUSDCNY["date"], "收盤（Yahoo Finance 日線）", f"software_ai/data/px/closes_{PX.DATE}.csv（{PXUSDCNY['source']}）", "Verified", ""),
  "sh_iss": ("已發行股份總數（2026-10-31，約數）", 9090, "百萬股", "2026-10-31", "媒體轉述 10 月股份變動月報表：「rose by 39,234 shares to 9.09 billion」；另有 3.76 百萬股已回購待註銷；精確股數未取得（HKEX 月報表原文未讀到）", SRC["shares"], "Interested-party", "二手轉述；三位有效數字"),
  "eps_b": ("3Q26 每股基本盈利（人民幣）", 7.059, "人民幣", "3Q26", "IFRS；權益持有人應佔盈利 63,612 ÷ 本數＝加權平均基本股數約 9,011 百萬股（Derived）", SRC["3Q26"], "Verified", ""),
  "eps_d": ("3Q26 每股攤薄盈利（人民幣）", 6.947, "人民幣", "3Q26", "IFRS；攤薄盈利另含聯營公司攤薄影響，非單純股數比", SRC["3Q26"], "Verified", ""),
  "ni_att_q3": ("3Q26 本公司權益持有人應佔盈利", 63612, "百萬人民幣", "3Q26", "IFRS", SRC["3Q26"], "Verified", ""),
  "bb_q3": ("3Q26 回購（約數）", 15.9, "百萬股", "3Q26", "約 15.9 百萬股、約 7.0 十億港元；FY2025 全年約 153.4 百萬股、約 80.0 十億港元", SRC["3Q26"], "Verified", ""),
  "cash": ("現金及現金等價物", 231717, "百萬人民幣", "2026-09-30", "綜合財務狀況表", SRC["3Q26b"], "Verified", ""),
  "td_c": ("定期存款（流動）", 215944, "百萬人民幣", "2026-09-30", "同上", SRC["3Q26b"], "Verified", ""),
  "td_nc": ("定期存款（非流動）", 41215, "百萬人民幣", "2026-09-30", "同上", SRC["3Q26b"], "Verified", ""),
  "debt_nc": ("借款（非流動）", 291379, "百萬人民幣", "2026-09-30", "同上", SRC["3Q26b"], "Verified", ""),
  "debt_c": ("借款（流動）", 88722, "百萬人民幣", "2026-09-30", "同上", SRC["3Q26b"], "Verified", ""),
  "notes": ("應付票據（非流動；流動為 0）", 159328, "百萬人民幣", "2026-09-30", "同上；2025-12-31 非流動 126,204、流動 10,542", SRC["3Q26b"], "Verified", ""),
  "netcash": ("淨現金（債務）（公司定義）", -13702, "百萬人民幣", "2026-09-30", "公司定義：現金及現金等價物＋定期存款＋其他流動性投資 − 借款 − 應付票據；3Q25 102,422、2Q26 58,191", SRC["3Q26"], "Interested-party", "公司自訂口徑"),
  "totcash": ("總現金（公司稱約 525.7 十億）", 525.7, "十億人民幣", "2026-09-30", "公司揭露（含其他流動性投資）", SRC["3Q26"], "Interested-party", "公司自訂口徑"),
  "lease": ("租賃負債（非流動 14,587＋流動 5,623）", 20210, "百萬人民幣", "2026-09-30", "IFRS 16；模型把租賃付款放進資本支出當量，故租賃負債不另列債務", SRC["3Q26b"], "Verified", ""),
  "nci": ("非控制性權益", 86363, "百萬人民幣", "2026-09-30", "綜合財務狀況表", SRC["3Q26b"], "Verified", ""),
  "inv_l": ("上市投資（聯營及其他，按公允價值）", 505400, "百萬人民幣", "2026-09-30", "公司揭露 505.4 十億（2026-06-30 為 487.2 十億）；不含附屬公司", SRC["3Q26"], "Interested-party", "公司揭露之投資組合市值"),
  "inv_u": ("非上市投資（帳面值）", 397200, "百萬人民幣", "2026-09-30", "公司揭露 397.2 十億（2026-06-30 為 387.9 十億）；帳面值非市值", SRC["3Q26"], "Interested-party", "管理層帳面估計"),
  "ppe": ("物業、廠房及設備（帳面）", 242500, "百萬人民幣", "2026-09-30", "2025-12-31 為 149,905", SRC["3Q26"], "Verified", ""),
  "capex_cash_q3": ("3Q26 資本開支付款（現金口徑）", 65100, "百萬人民幣", "3Q26", "公司稱「RMB65.1 billion, up 225% YoY」；電話會議財務長另稱 63.6 十億（自動轉錄，兩數不一致）", SRC["3Q26"], "Interested-party", "公司新聞稿文字揭露（非報表科目）"),
  "fcf_q3": ("3Q26 自由現金流", -69100, "百萬人民幣", "3Q26", "公司稱負 69.1 十億；不含算力預付款為正 16.9 十億；媒體內容付款 4.6 十億、租賃付款 2.0 十億", SRC["3Q26"], "Interested-party", "公司新聞稿文字揭露（非報表科目）"),
  "fcf_q2": ("2Q26 自由現金流", -13800, "百萬人民幣", "2Q26", "公司稱負 13.8 十億；不含算力預付款為 37.6 十億；資本開支付款 59.3 十億；經營現金流 52.7 十億", SRC["2Q26"], "Interested-party", "公司新聞稿文字揭露（非報表科目）"),
  "fcf_q1": ("1Q26 自由現金流", 56700, "百萬人民幣", "1Q26", "公司稱 56.7 十億，年增 20%", SRC["1Q26"], "Interested-party", "公司新聞稿文字揭露（非報表科目）"),
  "pre_q3": ("3Q26 算力預付款（推得）", 86000, "百萬人民幣", "3Q26", "不含預付款自由現金流 16.9 − 自由現金流（−69.1）＝86.0 十億", SRC["3Q26"], "Derived", ""),
  "pre_q2": ("2Q26 算力預付款（推得）", 51400, "百萬人民幣", "2Q26", "37.6 − (−13.8)＝51.4 十億", SRC["2Q26"], "Derived", ""),
  "cont_q3": ("3Q26 媒體內容付款＋租賃付款", 6600, "百萬人民幣", "3Q26", "4.6＋2.0 十億（公司自由現金流定義中扣除）", SRC["3Q26"], "Verified", ""),
  "fcf25": ("FY2025 自由現金流", 182600, "百萬人民幣", "FY2025", "公司稱 182.6 十億，年增 18%；FY2024 155.3 十億", SRC["4Q25"], "Verified", ""),
  "mau_q3": ("微信及 WeChat 合併月活躍賬戶", 1449, "百萬", "2026-09-30", "年增 2%、季增 0.7%；2025 年 3／6／9／12 月底 1,402／1,411／1,414／1,418", SRC["3Q26"], "Interested-party", "公司自揭 KPI"),
  "cloud_g": ("3Q26 雲端服務營收年增", 0.35, "比例", "3Q26", "公司稱雲端服務收入年增 35%（2Q26 電話會議稱 21%）；雲端營收金額未揭露", SRC["3Q26"], "Interested-party", "公司自揭 KPI；金額未揭露"),
  "wb_dau": ("WorkBuddy 日活躍使用者", 10, "百萬", "2026-11", "電話會議：逾 10 百萬 DAU，日耗逾 100 兆 token；近 7 日年化總營收逾 5 億美元；中國前 100 大企業 60% 為客戶", SRC["call3Q26"], "Interested-party", "管理層說法；自動轉錄"),
  "wb_tok": ("WorkBuddy 每日 token 消耗", 100e12, "token／日", "2026-11", "電話會議「over 100 trillion tokens per day」（下限）", SRC["3Q26"], "Interested-party", "管理層說法；下限"),
  "wb_arr": ("WorkBuddy 年化總營收（近 7 日）", 500, "百萬美元", "2026-11", "電話會議「exceeded US$500 million」（下限；總額口徑）", SRC["call3Q26"], "Interested-party", "管理層說法；自動轉錄"),
  "rd_q3": ("3Q26 研發開支", 32400, "百萬人民幣", "3Q26", "電話會議：年增 42%，主要用於模型與 AI 能力（含在一般及行政開支內）", SRC["call3Q26"], "Interested-party", "自動轉錄"),
  "mkt_gm": ("3Q26 營銷服務毛利率", 0.52, "比例", "3Q26", "電話會議：年減 4 個百分點，部分因 AI 營運成本與短劇內容成本", SRC["call3Q26"], "Interested-party", "自動轉錄"),
  "capex_guide": ("資本開支展望", 0, "—", "2026–2027", "電話會議：現金資本開支處於高峰，2026 年餘下時間至 2027 年在此水準上下，之後下降；2028 年『好很多』", SRC["call3Q26"], "Interested-party", "管理層說法；無數值"),
  "dps_final": ("每股股利：FY2025 末期股息（港元）", 5.3, "港元", "FY2025", "年增 17.8%；FY2024 為 4.50 港元", SRC["dps"], "Interested-party", "媒體轉述公司公告（The Standard；未讀公告原文）"),
  "beta_ss": ("β（StockAnalysis，5 年）", 0.75, "倍", "2026-11-14", "頁面更新日 2026-11-14；第二來源未取得", SRC["beta"], "Verified", ""),
  "rf": ("無風險利率（中國 10 年期國債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）", PXRF["tag"], PXRF.get("note") or ""),
  "cons_tp": ("共識目標價（財報後）", 566.13, "港元", "2026-12-12", "長橋：45 家機構、33 家買進評等，共識目標價 566.13 港元（2026-12-12 週報）；StockAnalysis 2026-11-20 為 42 位分析師平均 608.71（低 367.03、高 782.46）", SRC["cons"], "Interested-party", "賣方預估"),
  "cons_rev26": ("共識 FY2026 營收", 818300, "百萬人民幣", "2026-11-20", "StockAnalysis：平均 818.3 十億（低 811.5、高 825.4）", SRC["cons2"], "Interested-party", "賣方預估"),
  "cons_eps26": ("共識 FY2026 EPS（人民幣）", 28.33, "人民幣", "2026-11-20", "StockAnalysis：平均 28.33（低 24.52、高 29.84）；口徑未說明（可能為非 IFRS）", SRC["cons2"], "Interested-party", "賣方預估"),
  **{f"ps_{k.lower()}": (f"同業 P/S（TTM 營收口徑）：{k}", v["ps"], "倍", v["d"], f"{PSP['as_of']} 現價口徑；資料日早於現價日者於 Val 標逾期；Comparable 主腿", _PS["source"], "Derived", "") for k, v in _PS.get("peers", {}).items()},
}
SINGLE = SINGLE_BASE
NOTFOUND = ["新 AI 產品營收、虧損金額與其中折舊占比（公司只揭露『不含新 AI 產品』的非 IFRS 營業利益，虧損為推得值）", "雲端服務營收金額（只揭露年增率）",
            "FY2023、FY2024 增值服務子分部年度值（本土遊戲、國際遊戲、社交網絡）", "4Q24 營業成本與費用細項、1Q25 與 4Q24 以前的 EBITDA 定義原文",
            "精確已發行股數（HKEX 月報表原文；僅取得媒體轉述 9.09 十億）與股份獎勵計劃持有股數", "折舊年限（伺服器與 GPU）", "研發開支季度序列（只取得 3Q26）",
            "1Q26、2Q26 微信合併月活躍賬戶（2Q26 可由 3Q26 季增 0.7% 推得約 1,439）", "第二個股價來源", "中國 10 年期國債官方收盤值", "財報後 FY2027 共識（付費頁）",
            "現金口徑資本開支付款 1Q26（只取得 2Q26 59.3、3Q26 65.1 十億）"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc="", ret=None):
        rows.append([metric, val, unit, period, basis, src, ret or RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            if v is None:
                continue
            der = QDERIV.get((k, q))
            tag = "Derived" if der and der != "新聞稿揭露" else ("Interested-party" if k in ("exai", "nioi") else "Verified")
            add(QLAB[k], v, QUNIT.get(k, "百萬人民幣"), q, (der + "；" if der else "") + QBASIS.get(k, "IFRS 合併"), "騰訊業績新聞稿 " + q + "（" + SRC_Q[q] + "）", tag,
                "公司自訂口徑" if k == "exai" else ("非 IFRS 指標（公司定義）" if k == "nioi" else ""))
    for k, (lab, vals) in YDATA.items():
        for y, v, s, u in zip(YYR, vals, YSRC, YSRCU):
            if v is None:
                continue
            add(lab, v, "百萬人民幣", y, "IFRS 合併", "騰訊 " + s + "（" + u + "）", "Verified")
    for k, (lab, d) in YSUB.items():
        for y, v in d.items():
            add(lab, v, "百萬人民幣", y, "新聞稿以十億元揭露", "騰訊 FY2025 業績新聞稿（" + SRC["4Q25"] + "）", "Verified")
    MKT = {"px", "fxh", "fxu", "rf"} | {k for k in SINGLE if k.startswith("ps_")}
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i, RET_MKT if k in MKT else None)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_tencent.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_tencent.csv", len(rows), "列")
