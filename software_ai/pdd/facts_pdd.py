#!/usr/bin/env python3
"""拼多多（PDD Holdings，Nasdaq PDD，含 Temu）事實總帳：build_pdd.py 匯入本檔的 Q 序列、年度序列與 SINGLE；單獨執行時寫出 data/facts_pdd.csv。
金額百萬人民幣（US GAAP，會計年度＝曆年；2025 年以前的公告原文為人民幣千元，本檔除以 1,000），股數百萬股（普通股；1 ADS＝4 股），股價美元／ADS。擷取日 2026-12-21。
季度值：每季 6-K 業績公告（Exhibit 99.1）直接列單季數字，不需推算。公司只有單一營運分部（20-F 附註「Segment reporting」），不揭露國內主站與 Temu 的拆分。
標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
"""
import csv, datetime, importlib.util, json as _j, os

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-12-21"
RET_MKT = "2026-12-21"
SLUG, CODE = "pdd", "PDD"
_DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC = PX.close(CODE)
PXUSDCNY = PX.fx("USDCNY")
PXRF = PX.rf("CN")
# 本模型自有的中國 10 年期讀數（data/inputs/in.csv 的 rf 列）：共用利率檔 CN 為 2026-12-02 單一非官方讀數，
# 拼多多評等貼近界線，改取與現價同日（2026-12-18）的兩來源互核值；共用檔不改（其他模型照讀共用檔）。
with open(os.path.join(HERE, "data", "inputs", "in.csv"), newline="", encoding="utf-8") as _fh:
    _RFROW = next((r for r in csv.DictReader(_fh) if r["name"] == "rf"), None)
if _RFROW:
    PXRF = dict(PXRF, value=float(_RFROW["value"]), date=_RFROW["date"], source=_RFROW["source"], second_source=_RFROW["source2"] or None,
                tag=_RFROW["tag"], note=_RFROW["note_zh"], own=True)
PXRF_US = PX.rf("US")
PXDATE = datetime.date.fromisoformat(PXC["date"])
FXU = 1.0 / PXUSDCNY["rate"]          # 1 人民幣折合美元
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, SLUG + ".json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ.get("window"), method_version=_RMJ["method_version"])
RM_FILE = "software_ai/data/relmult_hist/out/pdd.json"
_PSF = f"peer_ps_{PX.DATE}_{SLUG}.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"][SLUG]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
_NAMES = {"BABA": ("阿里巴巴（BABA）", "US GAAP（ADS 美元計價，1 ADS＝8 股；營收人民幣由資料商換美元）", "中國電商（直接競爭者）"),
          "JD": ("京東（JD）", "US GAAP（ADS 美元計價，1 ADS＝2 股；營收換美元）", "中國電商（直接競爭者）"),
          "MEITUAN": ("美團（3690）", "IFRS（港元計價，營收人民幣換港元）", "中國電商與即時零售"),
          "KUAISHOU": ("快手（1024）", "IFRS（港元計價，營收人民幣；直播電商競爭者）", "中國電商與即時零售"),
          "SE": ("Sea（SE，Shopee）", "US GAAP（ADS 美元計價，1 ADS＝1 股；報表美元）", "跨境與新興市場電商平台"),
          "MELI": ("MercadoLibre（MELI）", "US GAAP（美元計價，報表美元）", "跨境與新興市場電商平台")}
_ROWS = {r["代號"]: r for r in csv.DictReader(open(os.path.join(_DATA, "relmult_hist", "peer_ps.d", PX.DATE, SLUG + ".csv"), encoding="utf-8-sig"))}
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"][SLUG]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"], "name": _NAMES[k][0], "acct": _NAMES[k][1], "grp": _NAMES[k][2], "q": _ROWS[k]["TTM 營收季末"].split("（")[0]} for k, v in _PG["peers"].items()}}

EDG = "https://www.sec.gov/Archives/edgar/data/1737806/"
DOC = {
    "3Q26": EDG + "000110465926130116/tm2630261d1_ex99-1.htm",   # 6-K 2026-11-19：3Q26 業績
    "2Q26": EDG + "000110465926100534/tm2623874d1_ex99-1.htm",   # 6-K 2026-08-25：2Q26
    "1Q26": EDG + "000110465926067186/tm2615739d1_ex99-1.htm",   # 6-K 2026-05-28：1Q26
    "4Q25": EDG + "000110465926034813/tm269789d1_ex99-1.htm",    # 6-K 2026-03-26：4Q25 與 FY2025
    "3Q25": EDG + "000110465925113490/tm2531580d1_ex99-1.htm",   # 6-K 2025-11-18
    "2Q25": EDG + "000110465925082502/tm2524268d1_ex99-1.htm",   # 6-K 2025-08-25
    "1Q25": EDG + "000110465925053013/tm2516198d1_ex99-1.htm",   # 6-K 2025-05-27
    "4Q24": EDG + "000110465925026115/tm259886d1_ex99-1.htm",    # 6-K 2025-03-20：4Q24 與 FY2024（FY2023 比較欄）
    "F20": EDG + "000110465926050727/pdd-20251231x20f.htm",       # 2025 年 20-F（2026-04-29）
    "AGM": EDG + "000110465926138825/tm2632309d1_6k.htm",         # 6-K 2026-12-18：2026 股東會結果
    "SA_FC": "https://stockanalysis.com/stocks/pdd/forecast/",
    "SA_STAT": "https://stockanalysis.com/stocks/pdd/statistics/",
    "HT": "https://pdf.dfcfw.com/pdf/H3_AP202605291822997115_1.pdf",   # 華泰證券 1Q26 點評（2026-05-29）
    "SDIC": "https://pdf.dfcfw.com/pdf/H3_AP202604081821066050_1.pdf", # 國投證券國際 4Q25 點評（2026-04-01）
    "CALL3": "https://ppc.land/temu-owner-pdd-cuts-marketing-spend-17-as-revenue-stalls/",   # 3Q26 電話會議媒體整理（2026-11-20）
}
QS = ["1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
SRC_Q = {q: DOC[q] for q in QS}
N = None
# 百萬人民幣（2025 各季公告為千元 ÷ 1,000；2026 各季公告即為百萬元）
QDATA = {
    "rev":      [95672.175, 103984.832, 108276.512, 123912.194, 106229, 112358, 108341],
    "oms":      [48722.171, 55703.222, 53347.570, 60010.065, 49936, 57637, 59819],
    "ts":       [46950.004, 48281.610, 54928.942, 63902.129, 56293, 54721, 48522],
    "oi":       [16085.563, 25792.899, 25025.924, 26197.745, 19566, 27764, 31164],
    "cogs":     [40947.100, 45858.933, 46840.159, 55155.561, 46893, 48017, 45243],
    "sm":       [33402.741, 27209.896, 30322.947, 34352.348, 33773, 29668, 25296],
    "rd":       [3577.828, 3591.279, 4332.173, 4994.884, 4418, 4567, 5059],
    "ga":       [1658.943, 1531.825, 1755.309, 3211.656, 1579, 2342, 1579],
    "fin_inc":  [223.125, 10422.628, 8565.241, 6372.854, -632, 13505, 5389],
    "fin_cost": [3019.152, -680.244, -313.582, -1265.015, -2176, -7957, -478],
    "eqm":      [-105.180, 37.097, 37.287, 159.801, -96, -38, 36],
    "tax":      [4480.831, 4818.923, 3986.686, 8446.316, 4115, 6092, 6570],
    "ni":       [14741.829, 30753.457, 29328.184, 23019.069, 12547, 27182, 29541],
    "sbc":      [2174.133, 1954.894, 2053.520, 1754.424, 1524, 1307, 1479],
    "ocf":      [15516.943, 21641.656, 45660.545, 24119.546, 16445, 25670, 43019],
}
QLAB = {"rev": "營收（合計）", "oms": "營收：線上行銷服務及其他", "ts": "營收：交易服務", "oi": "經營利潤（US GAAP，含股票薪酬）", "cogs": "營業成本",
        "sm": "銷售及行銷費用", "rd": "研發費用", "ga": "一般及行政費用", "fin_inc": "利息及投資收益淨額", "fin_cost": "匯兌損益＋其他收益（損失）淨額",
        "eqm": "權益法投資損益", "tax": "所得稅費用", "ni": "淨利（歸屬普通股股東）", "sbc": "股票薪酬（合計，分攤於各費用）", "ocf": "營業活動現金流量淨額"}
QUNIT = {}
QBASIS = {"ga": "公告單季值；4Q25＝經查核 20-F 全年 8,157.733 − 前三季公告（Derived；3 月公告單季為 1,689.726）", "oi": "公告單季值；4Q25＝經查核 20-F 全年 93,102.131 − 前三季公告（Derived；3 月公告單季為 27,719.675）", "ni": "公告單季值；4Q25＝經查核 20-F 全年 97,842.539 − 前三季公告（Derived；3 月公告單季為 24,540.999）",
          "fin_cost": "公告兩列相加：匯兌損益（Foreign exchange gain/(loss)）與其他收益（損失）淨額（Other income/(loss), net）；2Q26 其他損失 −7,399（公告未說明內容）",
          "sbc": "公告附註「Share-based compensation expenses included in」合計；非 GAAP 調節項",
          "oms": "公告附註 Revenues 分類；公司未揭露國內主站與 Temu 拆分", "ts": "同上；Temu 營收主要在本類（全託管模式以淨額認列為交易服務），多多買菜也在本類（20-F 營收認列說明）"}

YYR = ["FY2023", "FY2024", "FY2025"]
YSRC = {"FY2023": DOC["4Q24"], "FY2024": DOC["4Q25"], "FY2025": DOC["F20"]}
YDATA = {
    "y_rev": ("營收（合計）", [247639.205, 393836.097, 431845.713]),
    "y_oms": ("營收：線上行銷服務及其他", [153540.553, 197934.192, 217783.028]),
    "y_ts": ("營收：交易服務", [94098.652, 195901.905, 214062.685]),
    "y_cogs": ("營業成本", [91723.577, 153900.374, 188801.753]),
    "y_sm": ("銷售及行銷費用", [82188.870, 111300.533, 125287.932]),
    "y_ga": ("一般及行政費用", [4075.622, 7552.967, 8157.733]),
    "y_rd": ("研發費用", [10952.374, 12659.361, 16496.164]),
    "y_oi": ("經營利潤（US GAAP）", [58698.762, 108422.862, 93102.131]),
    "y_fin": ("營業外淨額（利息及投資收益、利息費用、匯兌、其他收益）", [10238.080 - 43.987 + 35.721 + 2952.579, 20553.493 + 587.866 + 3119.847, 25583.848 - 1966.622 + 2726.933]),
    "y_eqm": ("權益法投資損益", [-4.707, 17.225, 129.005]),
    "y_tax": ("所得稅費用", [11849.904, 20266.781, 21732.756]),
    "y_np": ("淨利", [60026.544, 112434.512, 97842.539]),
    "y_sbc": ("股票薪酬", [7078.794, 9883.564, 7936.971]),
    "y_da": ("折舊攤銷（現金流量表調節項）", [786.235, 708.763, 601.483]),
    "y_capex": ("資本支出（20-F 流動性一節）", [583.9, 967.1, 1145.1]),
    "y_opcf": ("營業活動現金流量淨額", [94162.531, 121929.292, 106938.690]),
}
YOPX = {}

SINGLE_BASE = {
  "px": ("股價（收盤，美元／ADS）", PXC["close"], "美元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利；software_ai/data/px 每週收盤檔）", "Yahoo Finance（GitHub Actions）", "Verified", ""),
  "fxu": ("美元兌人民幣（1 美元折合人民幣）", PXUSDCNY["rate"], "人民幣/US$", PXUSDCNY["date"], "收盤（Yahoo Finance 日線 CNY=X）", "Yahoo Finance（GitHub Actions）", "Verified", ""),
  "sh_b": ("加權平均普通股（基本，3Q26）", 5631, "百萬股", "3Q26", "公告損益表下方 Weighted-average number of ordinary shares（basic 5,631、diluted 5,897）", DOC["3Q26"], "Verified", ""),
  "sh_d": ("加權平均普通股（稀釋，3Q26）", 5897, "百萬股", "3Q26", "同上；稀釋含未歸屬 RSU 與購股權（庫藏股法）", DOC["3Q26"], "Verified", ""),
  "sh_20f": ("已發行普通股（20-F 封面）", 5693.585848, "百萬股", "2025-12-31", "5,693,585,848 股 A 類普通股、0 股 B 類；2026-03-18 同數（實益擁有權表）", DOC["F20"], "Verified", ""),
  "sh_agm": ("股東會出席表決權（2026-11-24 登記日）", 5675.324668, "百萬票", "2026-11-24", "出席 5,675,324,668 票＝總表決權 99.7% → 總表決權約 5,692 百萬（Derived）；與 20-F 封面一致", DOC["AGM"], "Verified", ""),
  "cash": ("現金及約當現金", 125518, "百萬人民幣", "2026-09-30", "簡明合併資產負債表", DOC["3Q26"], "Verified", ""),
  "rcash": ("受限制現金（不計入類現金）", 82197, "百萬人民幣", "2026-09-30", "同上；與應付商家款、商家保證金相對應", DOC["3Q26"], "Verified", ""),
  "st_inv": ("短期投資", 329862, "百萬人民幣", "2026-09-30", "同上", DOC["3Q26"], "Verified", ""),
  "oth_nca": ("其他非流動資產（主要為定存、持有至到期與可供出售債券、權益法投資）", 115747, "百萬人民幣", "2026-09-30", "同上；公告文字：mainly included time deposits, held-to-maturity debt securities, and available-for-sale debt securities", DOC["3Q26"], "Verified", ""),
  "pay_m": ("應付商家款", 111966, "百萬人民幣", "2026-09-30", "同上；營運負債（結算浮存）", DOC["3Q26"], "Verified", ""),
  "m_dep": ("商家保證金", 18895, "百萬人民幣", "2026-09-30", "同上；營運負債", DOC["3Q26"], "Verified", ""),
  "lease": ("租賃負債（流動 2,365＋非流動 2,415）", 4780, "百萬人民幣", "2026-09-30", "同上", DOC["3Q26"], "Verified", ""),
  "cb": ("可轉換公司債餘額", 0, "百萬人民幣", "2026-09-30", "資產負債表已無可轉債列（2025 年償還 5,228.7 百萬，20-F 現金流量表）；無其他有息負債", DOC["3Q26"], "Verified", ""),
  "ppe": ("物業、設備及軟體淨額", 6352, "百萬人民幣", "2026-09-30", "2025-12-31 為 1,306；供應鏈投資使帳面增加", DOC["3Q26"], "Verified", ""),
  "ppe25": ("物業、設備及軟體淨額（2025-12-31）", 1306, "百萬人民幣", "2025-12-31", "同上比較欄", DOC["3Q26"], "Verified", ""),
  "equity": ("股東權益合計", 475661, "百萬人民幣", "2026-09-30", "同上", DOC["3Q26"], "Verified", ""),
  "etr25": ("有效稅率 FY2025", 0.180, "比例", "FY2025", "所得稅 21,732.8 ÷ 稅前 120,968.2（Derived）；法定 25%，上海尋夢與上海禾桃為高新技術企業 15% 至 2026 年（20-F）", DOC["F20"], "Derived", ""),
  "beta_sa": ("β（StockAnalysis，5 年）", -0.11, "倍", "2026-12-11", "統計頁 Beta (5Y) −0.11；負值不可用作股權風險，改用同業類比", DOC["SA_STAT"], "Verified", ""),
  "rf": ("無風險利率（中國 10 年期國債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), (f"data/inputs/in.csv rf 列（{PXRF['source']}；{PXRF['second_source']}）" if PXRF.get("own") else f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）"), PXRF["tag"], PXRF.get("note") or ""),
  "rf_us": ("無風險利率（美國 10 年期公債，對照）", PXRF_US["value"], "比例", PXRF_US["date"], "殖利率；只作敏感度對照（美元投資人口徑）", f"software_ai/data/market_params_{PX.DATE}.json（{PXRF_US['source']}）", PXRF_US["tag"], PXRF_US.get("note") or ""),
  "cons_tp": ("共識平均目標價（36 位分析師）", 114.92, "美元", "2026-09-10", "StockAnalysis 預測頁，分析師資料更新 2026-09-10（3Q26 財報前）；中位 114.84、低 85.62、高 151.06；評等 Buy", DOC["SA_FC"], "Interested-party", "賣方預估"),
  "cons_rev26": ("共識營收 FY2026E", 466000, "百萬人民幣", "FY2026", "StockAnalysis 預測頁（2026-09-10 資料）；區間 444.3–479.4 十億", DOC["SA_FC"], "Interested-party", "賣方預估"),
  "ht_rev27": ("華泰證券：營收 FY2027E", 540607, "百萬人民幣", "FY2027", "2026-05-29 1Q26 點評：FY2026E 496,019、FY2027E 540,607、FY2028E 582,537；目標價 131.20 美元", DOC["HT"], "Interested-party", "賣方預估"),
  "ht_ni27": ("華泰證券：GAAP 淨利 FY2027E", 127720, "百萬人民幣", "FY2027", "同上；FY2026E 104,820；分部估值：主站 2026E 估值基礎 107,383 百萬（8 倍 PE）、Temu 2026E GMV 593,703 百萬（0.5 倍 P/GMV）、多多買菜 GMV 311,884 百萬", DOC["HT"], "Interested-party", "賣方預估"),
  "ht_temu_gmv": ("華泰證券：Temu GMV FY2026E", 593703, "百萬人民幣", "FY2026", "同上（SOTP 估值基礎；公司未揭露 GMV）", DOC["HT"], "Interested-party", "賣方估計"),
  "sdic_ts26": ("國投證券國際：交易服務營收 FY2026E", 250296, "百萬人民幣", "FY2026", "2026-04-01 4Q25 點評：交易服務 +17%、線上行銷 237,321（+9%）；營收 487,617；4Q25 交易服務 +19% 歸因 Temu 好於預期", DOC["SDIC"], "Interested-party", "賣方預估"),
  "call3": ("3Q26 電話會議（定性）", 0, "—", "3Q26", "管理層只稱「global business」面對新的貿易與監管挑戰、中小商家壓力大；國內競爭「no platform is pulling back」；仍在「strategic investment phase」；百億商家扶持延伸到研發、生產與履約；未提 Temu 名稱、關稅或小額豁免", DOC["CALL3"], "Interested-party", "管理層說法經媒體整理"),
  **{f"ps_{k.lower()}": (f"同業 P/S（TTM 營收口徑）：{k}", v["ps"], "倍", v["d"], f"{PSP['as_of']} 現價口徑；Comparable 主腿", PSP["source"], "Derived", "") for k, v in PSP.get("peers", {}).items()},
}
SINGLE = SINGLE_BASE
NOTFOUND = ["國內主站與 Temu 的營收、經營利潤拆分（公司只有單一營運分部；賣方也只給 Temu GMV 與主站估值基礎）",
            "Temu 的 GMV、抽成率、各地區營收與關稅實際成本（公司未揭露；3Q26 公告未提 Temu 名稱）",
            "季度折舊攤銷與季度資本支出（季報只列營業與投資現金流合計；9M26 資本支出以帳面變動推估）",
            "2026 年 RSU 與選擇權的新授予、行權與失效（用 2025-12-31 餘額：選擇權 355.189、RSU 55.599 百萬股，20-F 附註 14）",
            "3Q26 財報後的賣方共識目標價（StockAnalysis 預測頁停在 2026-09-10）",
            "可用的自身 β（資料商 5 年 β 為 −0.11，不可用）；對中國或美國大盤自行迴歸未做",
            "第三方 AI 代理下單占比、AI 廣告工具帶動的廣告消耗、PDD 自用 AI 的推論成本與呼叫量（公司未揭露）",
            "中國 10 年期國債官方收盤值（現讀 Trading Economics 讀數）"]


def facts_rows():
    rows = []

    def add(metric, val, unit, period, basis, src, tag, inc="", ret=None):
        rows.append([metric, val, unit, period, basis, src, ret or RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            if v is None:
                continue
            add(QLAB[k], v, QUNIT.get(k, "百萬人民幣"), q, QBASIS.get(k, "US GAAP 合併；公告單季值"), "PDD 6-K 業績公告 " + q + "（" + SRC_Q[q] + "）", "Verified")
    for k, (lab, vals) in YDATA.items():
        for y, v in zip(YYR, vals):
            add(lab, round(v, 3), "百萬人民幣", y, "US GAAP 合併", "PDD " + y + " 第四季業績公告或 20-F（" + YSRC[y] + "；資本支出與折舊見 " + DOC["F20"] + "）", "Verified")
    MKT = {"px", "fxu", "rf", "rf_us"} | {k for k in SINGLE if k.startswith("ps_")}
    for k, (m, v, u, p, b, s, t, i) in SINGLE.items():
        add(m, v, u, p, b, s, t, i, RET_MKT if k in MKT else None)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明，或不入模型", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_pdd.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_pdd.csv", len(rows), "列")
