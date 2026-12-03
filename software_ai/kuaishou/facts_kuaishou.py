#!/usr/bin/env python3
"""快手（港交所 1024）事實總帳：build_kuaishou.py 匯入本檔的 Q 序列與 SINGLE；單獨執行時寫出 data/facts_kuaishou.csv。
金額百萬人民幣（IFRS，會計年度＝曆年），每股單位人民幣（股價與股利另註港元），股數百萬股，使用者數百萬。擷取日 2026-11-29。
標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-11-29"
RET_MKT = "2026-12-03"   # 市場輸入（現價、匯率、rf、同業 P/S、相對倍數）的讀取日
# 全批統一市場輸入（工作單 G14）：現價、匯率、rf 讀 data/px、data/market_params；同業 P/S 與相對倍數讀 data/relmult_hist/out。不寫死。
_DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC = PX.close("KUAISHOU")
PXUSDHKD = PX.fx("USDHKD")
PXUSDCNY = PX.fx("USDCNY")
PXRF = PX.rf("CN")
PXDATE = datetime.date.fromisoformat(PXC["date"])
FXH = PXUSDHKD["rate"] / PXUSDCNY["rate"]      # 1 人民幣折合港元（兩個美元匯率交叉）
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, "kuaishou.json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
RM_FILE = "software_ai/data/relmult_hist/out/kuaishou.json"
_PSF = f"peer_ps_{PX.DATE}_kuaishou.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"]["kuaishou"]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"META": ("Meta（META）", "US GAAP（美元，TTM 營收）", "社群與廣告"), "PINS": ("Pinterest（PINS）", "US GAAP（美元，TTM 營收）", "社群與廣告"),
          "RDDT": ("Reddit（RDDT）", "US GAAP（美元，TTM 營收）", "社群與廣告"), "TENCENT": ("騰訊（0700）", "IFRS（港元計價，營收人民幣；P/S 取資料商市值÷TTM 營收）", "中國網路平台"),
          "BIDU": ("百度（BIDU）", "US GAAP／IFRS（ADS 美元計價；P/S 取資料商市值÷TTM 營收）", "中國網路平台"), "WB": ("微博（WB）", "US GAAP（ADS 美元計價；P/S 取資料商市值÷TTM 營收）", "中國網路平台")}
_ROWS = {r["代號"]: r for r in __import__("csv").DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, "kuaishou.csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"]["kuaishou"]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _ROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}
IRB = "https://ir.kuaishou.com/"
DECK = {
    "3Q26": IRB + "static-files/e82439cf-ae56-4261-bf0d-23ac328b71ae",
    "2Q26": IRB + "static-files/3dd8a357-fa7b-4388-b023-f1105b05e4de",
    "1Q26": IRB + "static-files/51eda7e7-a9e8-43c1-b688-43f131104d98",
    "4Q25": IRB + "system/files-encrypted/nasdaq_kms/assets/2026/03/25/4-55-51/HKEX-EPS_20260325_12066247_0.pdf",
    "4Q24": IRB + "system/files-encrypted/nasdaq_kms/assets/2025/03/25/4-45-56/HKEX-EPS_20250325_11583382_0.pdf",
    "AR25": IRB + "system/files-encrypted/nasdaq_kms/assets/2026/04/24/18-14-04/Eng%20Annual%20report%202025.pdf",
    "IR26": IRB + "system/files-encrypted/nasdaq_kms/assets/2026/09/08/10-47-47/Interim%202026.pdf",
    "AR23": IRB + "system/files-encrypted/nasdaq_kms/assets/2024/04/22/19-26-33/2023%20AR_EN.pdf",
    "AR22": IRB + "system/files-encrypted/nasdaq_kms/assets/2024/07/19/8-21-13/E_Annual%20Report%202022%20edit.pdf",
}
HKEX0706 = "https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0706/2026070602205.pdf"
QS = ["4Q24", "1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
# 各季取該季新聞稿／業績公告，或後一年同季新聞稿的比較欄
SRC_Q = {"4Q24": DECK["4Q25"], "1Q25": DECK["1Q26"], "2Q25": DECK["2Q26"], "3Q25": DECK["3Q26"], "4Q25": DECK["4Q25"],
         "1Q26": DECK["1Q26"], "2Q26": DECK["2Q26"], "3Q26": DECK["3Q26"]}
N = None
QDATA = {  # 百萬人民幣；DAU／MAU 百萬；ARPU＝線上營銷服務營收÷平均 DAU（人民幣／季）
    "rev":   [35384, 32608, 35046, 35554, 39568, 33716, 35535, 31592],
    "oms":   [20620, 17977, 19765, 20102, 23618, 19643, 20639, 17871],
    "ls":    [9846, 9814, 10044, 9574, 9655, 8492, 8690, 7752],
    "os":    [4918, 4817, 5237, 5878, 6295, 5581, 6206, 5969],
    "cogs":  [16261, 14816, 15542, 16120, 17749, 16467, 17207, 16376],
    "sm":    [11317, 9897, 10503, 10420, 11409, 10333, 9922, 9483],
    "adm":   [866, 828, 897, 688, 930, 766, 895, 1566],
    "rd":    [3451, 3298, 3400, 3650, 4143, 3621, 4581, 5178],
    "oinc":  [187, 53, 16, 27, 74, 245, 33, 85],
    "ogain": [592, 437, 569, 596, 379, 821, 794, 291],
    "oi":    [4268, 4259, 5289, 5299, 5790, 3595, 3757, -635],
    "fin":   [19, -24, -54, -40, -31, -173, -258, -288],
    "eqm":   [-1, 2, -12, 3, -9, -13, -2, -5],
    "pbt":   [4286, 4237, 5223, 5262, 5750, 3409, 3497, -928],
    "tax":   [312, 258, 301, 773, 516, 504, 345, 31],
    "ni":    [3974, 3979, 4922, 4489, 5234, 2905, 3152, -959],
    "sbc":   [636, 604, 716, 651, 669, 533, 778, 1408],
    "ebitda": [6869, 6434, 7715, 7653, 8037, 6230, 7122, 3894],
    "dep":   [1093, 782, 885, 1031, 1205, 1364, 1745, 1946],
    "rou":   [756, 768, 831, 802, 814, 799, 845, 872],
    "amort": [26, 22, 26, 21, 8, 16, 16, 15],
    "dau":   [401.0, 408.0, 408.9, 416.2, 407.7, 412.7, 412.3, 417.3],
    "mau":   [735.6, 711.7, 714.8, 731.1, 740.7, 771.7, 797.3, 818.5],
    "arpu":  [51.4, 44.1, 48.3, 48.3, 57.9, 47.6, 50.1, 42.8],
    "dom_rev": [34089, 31293, 33746, 34400, 38263, 32554, 34356, 30327],
    "ovs_rev": [1295, 1315, 1300, 1154, 1305, 1162, 1179, 1265],
    "dom_oi": [4361, 4345, 5401, 5391, 6065, 3093, 3733, 420],
    "ovs_oi": [-236, 28, 19, -64, -59, -31, -25, -23],
    "una_oi": [143, -114, -131, -28, -216, 533, 49, -1032],
    "kling": [N, N, N, 300, 340, 650, 850, N],      # 可靈 AI 營收：公司只揭露下限（「逾」）或單季值；3Q26 未揭露
}
QLAB = {"rev": "合併營收", "oms": "線上營銷服務營收", "ls": "直播營收", "os": "其他服務營收（含電商、遊戲、可靈 AI）",
        "cogs": "營業成本", "sm": "銷售及營銷費用", "adm": "行政費用", "rd": "研發費用", "oinc": "其他收入", "ogain": "其他利得淨額",
        "oi": "營業利益（損失）", "fin": "財務收益（費用）淨額", "eqm": "權益法投資損益", "pbt": "稅前利益（損失）", "tax": "所得稅費用", "ni": "期間利益（損失）合計",
        "sbc": "股票薪酬（公司揭露）", "ebitda": "調整後 EBITDA（公司定義，非 IFRS）", "dep": "折舊：不動產及設備", "rou": "折舊：使用權資產", "amort": "攤銷：無形資產",
        "dau": "快手 App 平均日活躍使用者（DAU）", "mau": "快手 App 平均月活躍使用者（MAU）", "arpu": "線上營銷服務營收 ÷ DAU（人民幣／季）",
        "dom_rev": "國內分部營收", "ovs_rev": "海外分部營收", "dom_oi": "國內分部營業利益", "ovs_oi": "海外分部營業利益（損失）", "una_oi": "未分攤項目營業利益（損失）",
        "kling": "可靈 AI 營收（公司揭露下限「逾」或單季值）"}
QUNIT = {"dau": "百萬人", "mau": "百萬人", "arpu": "人民幣"}
QBASIS = {"kling": "公司只揭露下限（3Q25「逾 3 億」、1Q26「逾 6.5 億」、2Q26「逾 8.5 億」）或單季值（4Q25 3.4 億）；1Q25、2Q25 未取得；3Q26 未揭露，模型以 Assumed 補（In 頁）",
          "ni": "合計（含非控制權益；歸屬母公司拆分見 FY 與季簡報）", "ebitda": "公司自訂非 IFRS 口徑", "sbc": "非現金費用；公司自訂調節項",
          "dau": "快手 App", "arpu": "公司揭露：線上營銷服務平均每 DAU 營收"}

# 年度（FY2021–FY2025）。FY2024、FY2025 取 4Q25 業績公告與 2025 年報；FY2021–FY2023 見下方 YDATA_OLD（取自歷年年報，缺者 None）
YYR = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
YSRC = ["2022 年報（FY2021 比較欄）", "2022 年報", "FY2024 業績公告比較欄（FY2023；ir.kuaishou.com 4Q24 公告 PDF）", "4Q24 業績公告（FY2024）／4Q25 比較欄", "4Q25 業績公告（FY2025）"]
YDATA = {
    "y_oms": ("線上營銷服務營收", [N, N, 60304, 72419, 81462]),
    "y_ls": ("直播營收", [N, N, 39054, 37061, 39087]),
    "y_os": ("其他服務營收", [N, N, 14112, 17418, 22227]),
    "y_rev": ("合併營收", [81082, 94183, 113470, 126898, 142776]),
    "y_gp": ("毛利", [34030, 42131, 57391, 69292, 78549]),
    "y_oi": ("營業利益（損失）", [N, N, 6431, 15287, 20637]),
    "y_ni": ("期間利益（損失）", [-78077, -13689, 6399, 15344, 18624]),
}
YOPX = {   # FY2024、FY2025 費用與損益（4Q25 業績公告）
    "y_cogs": ("營業成本", {"FY2024": 57606, "FY2025": 64227}),
    "y_sm": ("銷售及營銷費用", {"FY2024": 41105, "FY2025": 42229}),
    "y_adm": ("行政費用", {"FY2024": 2916, "FY2025": 3343}),
    "y_rd": ("研發費用", {"FY2024": 12199, "FY2025": 14491}),
    "y_ogain": ("其他利得淨額", {"FY2023": 410, "FY2024": 1682, "FY2025": 1981}),
    "y_fin": ("財務收益（費用）淨額", {"FY2023": 539, "FY2024": 236, "FY2025": -149}),
    "y_eqm": ("權益法投資損益", {"FY2023": -81, "FY2024": -29, "FY2025": -16}),
    "y_pbt": ("稅前利益", {"FY2023": 6889, "FY2024": 15494, "FY2025": 20472}),
    "y_tax": ("所得稅費用", {"FY2023": 490, "FY2024": 150, "FY2025": 1848}),
    "y_sbc": ("股票薪酬", {"FY2024": 2349, "FY2025": 2640}),
    "y_dep": ("折舊：不動產及設備", {"FY2024": 4064, "FY2025": 3903}),
    "y_rou": ("折舊：使用權資產", {"FY2024": 2972, "FY2025": 3215}),
    "y_amort": ("攤銷：無形資產", {"FY2024": 104, "FY2025": 77}),
    "y_ebitda": ("調整後 EBITDA（公司定義）", {"FY2024": 24770, "FY2025": 29839}),
    "y_opcf": ("營業活動現金流量", {"FY2024": 29787, "FY2025": 26716}),
}

_PS = PSP
SINGLE_BASE = {
  # key: (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)
  "px": ("股價（收盤，港元）", PXC["close"], "港元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）", f"software_ai/data/px/closes_{PX.DATE}.csv（{PXC['source']}）", "Verified", ""),
  "fxh": ("港元兌人民幣（1 人民幣折合港元）", FXH, "港元/人民幣", PXUSDHKD["date"], f"美元兌港元 {PXUSDHKD['rate']:.5f} ÷ 美元兌人民幣 {PXUSDCNY['rate']:.4f}（兩者同日 Yahoo Finance 收盤交叉）", f"software_ai/data/px/closes_{PX.DATE}.csv（FX_USDHKD、FX_USDCNY）", "Derived", ""),
  "fxu": ("人民幣兌美元（1 美元折合人民幣）", PXUSDCNY["rate"], "人民幣/US$", PXUSDCNY["date"], "收盤（Yahoo Finance 日線）", f"software_ai/data/px/closes_{PX.DATE}.csv（{PXUSDCNY['source']}）", "Verified", ""),
  "sh_issued": ("已發行股份總數（A 類 665,116,298＋B 類 3,661,791,356）", 4326.907654, "百萬股", "2026-06-30", "2026 中期報告 p.34、p.37（法定申報）", DECK["IR26"], "Verified", ""),
  "bb_q3": ("2026Q3 回購股數（B 類）", 39.1322, "百萬股", "2026Q3", "7 月 12,297,200；8 月 18,466,000；9 月 8,369,000；總價約 1,408.4 百萬港元；3Q26 業績公告原文：公司已註銷全部回購股份、未持有庫藏股（cancelled all the Shares Repurchased and did not hold any treasury shares）", DECK["3Q26"], "Verified", ""),
  "dil_h1": ("2026H1 稀釋調整股數（購股權與 RSU，公司庫藏股法）", 89.0, "百萬股", "2026H1", "H1 加權基本 4,308、稀釋 4,397；2Q26 單季調整 61、1Q26 97", DECK["2Q26"], "Verified", ""),
  "rsu_out": ("RSU 流通在外（Post-IPO 計畫 9,135,920＋2023 激勵計畫 156,027,536）", 165.163456, "百萬股", "2026-06-30", "中期報告 p.42、p.46；選擇權：Pre-IPO 16,598,224＋Post-IPO 23,343,073＋2023 計畫 2,909,450＝42.85 百萬股，加權履約價未揭露", DECK["IR26"], "Verified", ""),
  "cash": ("現金及約當現金", 27591, "百萬人民幣", "2026-09-30", "合併財務狀況表", DECK["3Q26"], "Verified", ""),
  "dep_s": ("短期定期存款", 17438, "百萬人民幣", "2026-09-30", "同上", DECK["3Q26"], "Verified", ""),
  "dep_l": ("長期定期存款", 7918, "百萬人民幣", "2026-09-30", "同上", DECK["3Q26"], "Verified", ""),
  "fv_c": ("以公允價值衡量之金融資產（流動）", 47137, "百萬人民幣", "2026-09-30", "FVTPL；理財與結構性存款等；公司「可用資金」口徑含此項", DECK["3Q26"], "Verified", ""),
  "fv_nc": ("以公允價值衡量之金融資產（非流動）", 28893, "百萬人民幣", "2026-09-30", "FVTPL；含非上市股權投資，第三層公允價值為管理層估計", DECK["3Q26"], "Verified", ""),
  "debt_nc": ("借款（非流動）", 14673, "百萬人民幣", "2026-09-30", "含 2026-01 發行之高級票據：US$600M 4.125% 2031、US$900M 4.750% 2036、RMB3.5B 2.450% 2031", DECK["3Q26"], "Verified", ""),
  "debt_c": ("借款（流動）", 12638, "百萬人民幣", "2026-09-30", "合併財務狀況表", DECK["3Q26"], "Verified", ""),
  "lease": ("租賃負債（流動 3,568＋非流動 8,492）", 12060, "百萬人民幣", "2026-09-30", "IFRS 16 全部租賃；模型不計入淨債務（營業租賃口徑，使用權資產折舊留在營業成本），敏感度另列", DECK["3Q26"], "Verified", ""),
  "kl_liab": ("贖回金融負債（北京可靈增資，外部投資人持分）", 15359, "百萬人民幣", "2026-09-30", "增資總額約 19,801.84 百萬人民幣（約 2,905.33 百萬美元），2026-10-30 完成；以 8% 單利年報酬計提；Q3 現金流入 17.9 十億", DECK["3Q26"], "Verified", ""),
  "nci": ("非控制權益", 36, "百萬人民幣", "2026-09-30", "合併財務狀況表", DECK["3Q26"], "Verified", ""),
  "avail": ("公司定義之可用資金", 127200, "百萬人民幣", "2026-09-30", "公司揭露；口徑含現金、定存、金融資產", DECK["3Q26"], "Interested-party", "管理層自訂口徑"),
  "ppe": ("不動產及設備（帳面）", 34424, "百萬人民幣", "2026-09-30", "2025-12-31 為 22,869", DECK["3Q26"], "Verified", ""),
  "capex25": ("資本支出 FY2025（購置不動產、設備與無形資產）", 14900, "百萬人民幣", "FY2025", "2025 年報 p.35「RMB14.9 billion」；不動產及設備增加（附註 9）12,004、FY2024 6,600", DECK["AR25"], "Verified", ""),
  "capex_q1": ("資本支出 1Q26", 12100, "百萬人民幣", "1Q26", "公司稱「RMB12.1 billion」", DECK["1Q26"], "Verified", ""),
  "capex_q2": ("資本支出 2Q26", 5900, "百萬人民幣", "2Q26", "公司稱約「RMB5.9 billion」", DECK["2Q26"], "Verified", ""),
  "capex_q3": ("資本支出 3Q26", 2900, "百萬人民幣", "3Q26", "3Q26 業績公告原文「purchase of property, equipment and intangible assets of RMB2.9 billion」（獨立核對引述；本次未回頭重讀原公告）", DECK["3Q26"], "Verified", ""),
  "opcf_9m": ("營業活動現金流量 9M26", 10735, "百萬人民幣", "9M26", "1Q26 3,125、2Q26 5,919、3Q26 1,691", DECK["3Q26"], "Verified", ""),
  "dps_final": ("每股股利：FY2025 期末股息（港元）", 0.69, "港元", "FY2025", "約 3.0 十億港元，2026-07 發放；FY2025 特別股息每股 0.46 港元（約 2.0 十億港元，2025-10 發放）", DECK["4Q25"], "Verified", ""),
  "dps_spec": ("每股股利：FY2025 特別股息（港元）", 0.46, "港元", "FY2025", "2025-08-21 宣布，2025-10 發放；是否經常性：公司未說明", DECK["4Q25"], "Verified", ""),
  "emp": ("員工數", 24202, "人", "2025-12-31", "2025 年報 p.42", DECK["AR25"], "Verified", ""),
  "gmv25": ("電商 GMV FY2025", 1598070.7, "百萬人民幣", "FY2025", "FY2024 為 1,389,582.3；4Q25 521,823.2（+12.9%）；2026 各季公司未再揭露 GMV 金額", DECK["4Q25"], "Verified", ""),
  "time_q4": ("每 DAU 日均使用時長", 126.0, "分鐘", "4Q25", "2026 各季只稱「較去年同期下降」，未給數值", DECK["4Q25"], "Verified", ""),
  "aigc_q4": ("AIGC 帶動的營銷消耗", 4000, "百萬人民幣", "4Q25", "公司稱 AIGC 驅動營銷支出約 RMB4.0 billion（40 億元）；占線上營銷服務營收 16.9%（Derived）", DECK["4Q25"], "Interested-party", "管理層向市場說明 AI 成效，無對照組"),
  "kl_q4_25": ("可靈 AI 營收 4Q25", 340, "百萬人民幣", "4Q25", "2025 年報 p.11；2025-12 月營收逾 20 百萬美元，ARR 約 240 百萬美元", DECK["AR25"], "Interested-party", "管理層自揭 KPI"),
  "kl_q3_25": ("可靈 AI 營收 3Q25（逾）", 300, "百萬人民幣", "3Q25", "公司稱「逾 3 億」（下限）", "https://hao.cnyes.com/post/209181（3Q25 新聞稿轉述）", "Interested-party", "管理層自揭 KPI；下限"),
  "kl_q1_26": ("可靈 AI 營收 1Q26（逾）", 650, "百萬人民幣", "1Q26", "年增逾 300%；2026-03 年化營收（ARR）約 500 百萬美元", DECK["1Q26"], "Interested-party", "管理層自揭 KPI；下限"),
  "kl_q2_26": ("可靈 AI 營收 2Q26（逾）", 850, "百萬人民幣", "2Q26", "年增逾 200%；H1 年增接近 250%（中期報告 p.8）", DECK["2Q26"], "Interested-party", "管理層自揭 KPI；下限"),
  "kl_fy25": ("可靈 AI 營收 FY2025（備考）", 1100, "百萬人民幣", "FY2025", "北京可靈增資公告之備考營收，約 11 億；媒體（Bamboo Works）轉述，未回原公告核對；FY2025 公司合併報表未單列", "https://thebambooworks.com/kuaishous-ai-ace-valued-at-18-billion-as-countdown-to-spinoff-begins/", "Interested-party", "管理層／交易文件自揭，且為融資背景"),
  "kl_loss25": ("北京可靈淨損失 FY2025", -1900, "百萬人民幣", "FY2025", "約 19 億；FY2024 約 5 億；2025 年底淨資產約 −9 百萬；媒體轉述交易公告，未回原公告核對", "https://thebambooworks.com/kuaishous-ai-ace-valued-at-18-billion-as-countdown-to-spinoff-begins/", "Interested-party", "交易文件，媒體轉述"),
  "kl_val": ("北京可靈增資投前估值", 15000, "百萬美元", "2026-07", "投前約 15 十億美元（公告稱商業上可支持）；外部投資人約 16.2% 至 16.7% 股權；贖回條件：2031-10-30 前未上市，可按原價加 8% 單利要求回購", "https://fourweekmba.com/ai-kling-ai-closes-2-9b-round-as-two-investors-miss-payment/", "Interested-party", "交易文件，媒體轉述；估值為談判價"),
  "tencent": ("騰訊減持（B 類股）", 272.9477, "百萬股", "2026-07-06", "場外大宗交易；持股由約 15.68% 降至 9.37%；同公告：2024-05 起回購計畫累計 174.84 百萬股、總價 8.35 十億港元（計畫上限 16 十億港元）", HKEX0706, "Verified", ""),
  "beta_ss": ("β（StockAnalysis，5 年月）", 1.27, "倍", "2026-10-15", "頁面資料日 2026-10-15", "https://stockanalysis.com/quote/hkg/1024/statistics/", "Verified", ""),
  "rf": ("無風險利率（中國 10 年期國債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）", PXRF["tag"], PXRF.get("note") or ""),
  "cons_tp": ("共識平均目標價（財報前）", 47.82, "港元", "2026-10-15", "StockAnalysis 32 位分析師，頁面資料日 2026-10-15（Q3 財報 2026-11-19 之前，只作歷史對照）", "https://stockanalysis.com/quote/hkg/1024/statistics/", "Interested-party", "賣方預估"),
  "guide_q4": ("公司展望（4Q26）", 0, "—", "4Q26", "「營收與獲利可能持續承壓」；無數值指引；稱將加強核心業務成本控制並持續股東回報", DECK["3Q26"], "Interested-party", "管理層說法"),
  **{f"ps_{k.lower()}": (f"同業 P/S（TTM 營收口徑）：{k}", v["ps"], "倍", v["d"], f"{PSP['as_of']} 現價口徑；資料日早於現價日者於 Val 標逾期；Comparable 主腿", _PS["source"], "Derived", "") for k, v in _PS.get("peers", {}).items()},
}
SINGLE = SINGLE_BASE
NOTFOUND = ["可靈 AI 3Q26 營收（公司只稱貢獻其他服務成長）與 1Q25、2Q25 單季值", "AI 推論成本金額、GPU 數量與影片生成每秒算力成本（Tokenomics v22.0 無影片生成名稱，待 AI供應鏈 登錄）",
            "AIGC 營銷消耗之每期值（只有 4Q25 約 40 億元）與其增量毛利", "年度折舊年限（伺服器與 GPU）", "歸屬母公司淨利 3Q25 與 4Q 單季（FY 值已取得）",
            "FY2021–FY2022 分部（線上營銷／直播／其他）年度營收與營業利益（FY2023 已由 FY2024 業績公告比較欄取得）", "第二個股價來源（現價為 Yahoo Finance 單一來源）", "財報後（2026-11-19 後）賣方共識與目標價",
            "選擇權加權履約價", "北京可靈增資公告原文（媒體轉述，未回原文核對）", "中國 10 年期國債官方收盤值", "同業 P/S 的逐家收盤價與股數（資料庫以資料商市值 ÷ TTM 營收取得）"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc="", ret=None):
        rows.append([metric, val, unit, period, basis, src, ret or RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            if v is None:
                continue
            tag = "Interested-party" if k == "kling" else "Verified"
            add(QLAB[k], v, QUNIT.get(k, "百萬人民幣"), q, QBASIS.get(k, "IFRS 合併；非控制權益併入合計"), "快手業績公告／新聞稿 " + q + "（" + SRC_Q[q] + "）；頁：損益表、非 IFRS 調節、營運指標（頁碼未逐頁記錄）", tag,
                "管理層自揭 KPI；下限" if k == "kling" else "")
    for k, (lab, vals) in YDATA.items():
        for y, v, s in zip(YYR, vals, YSRC):
            if v is None:
                continue
            add(lab, v, "百萬人民幣", y, "IFRS 合併", "快手 " + s + "；2025 年報 p.8 五年摘要（" + DECK["AR25"] + "）", "Verified")
    for k, (lab, d) in YOPX.items():
        for y, v in d.items():
            add(lab, v, "百萬人民幣", y, "IFRS 合併", "快手 4Q25 業績公告（" + DECK["4Q25"] + "）；頁：年度損益／非 IFRS 調節／現金流量表（頁碼未逐頁記錄）", "Verified")
    MKT = {"px", "fxh", "fxu", "rf"} | {k for k in SINGLE if k.startswith("ps_")}
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i, RET_MKT if k in MKT else None)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_kuaishou.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_kuaishou.csv", len(rows), "列")
