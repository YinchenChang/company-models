#!/usr/bin/env python3
"""Kakao（035720）事實總帳：build_kakao.py 匯入本檔的 Q 序列與 SINGLE；單獨執行時寫出 data/facts_kakao.csv。
金額十億韓元（K-IFRS，會計年度＝曆年；持續營業口徑：2026 年起已把 Kakao Games 與 Kakao Healthcare 列為停業單位，IR Fact Sheet 重編 1Q25 起各季），
EPS 與股價韓元，股數百萬股。擷取日 2026-11-29。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
Fact Sheet 原值單位為百萬韓元，本檔除以 1000 轉十億韓元。
"""
import csv, datetime, importlib.util, os, json as _j

HERE = os.path.dirname(os.path.abspath(__file__))
RET = "2026-11-29"
RET_MKT = "2026-12-03"   # 市場輸入（現價、匯率、rf、同業 P/S、相對倍數）的讀取日
# 全批統一市場輸入（工作單 G14）：現價、匯率、rf 讀 data/px、data/market_params；同業 P/S 與相對倍數讀 data/relmult_hist/out。不寫死。
_DATA = os.path.join(HERE, "..", "data")
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(_DATA, "tools", "px.py"))
PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
PXC = PX.close("KAKAO")
PXFX = PX.fx("USDKRW")
PXRF = PX.rf("KR")
PXDATE = datetime.date.fromisoformat(PXC["date"])
_OUT = os.path.join(_DATA, "relmult_hist", "out")
_RMJ = _j.load(open(os.path.join(_OUT, "kakao.json"), encoding="utf-8"))
RMG = dict(_RMJ["groups"]["all"], window=_RMJ["window"], method_version=_RMJ["method_version"])
RM_FILE = "software_ai/data/relmult_hist/out/kakao.json"
_PSF = f"peer_ps_{PX.DATE}_kakao.json"
_PSJ = _j.load(open(os.path.join(_OUT, _PSF), encoding="utf-8"))
_PG = _PSJ["companies"]["kakao"]["groups"]["all"]
assert _PSJ["as_of"] == PXC["date"], "同業 P/S 資料日與現價日不一致"
PSP = {"as_of": _PSJ["as_of"], "source": f"software_ai/data/relmult_hist/out/{_PSF}（{_PSJ['source']}）", "own_ps": _PSJ["companies"]["kakao"]["own_ps"],
       "peer_median_ps": _PG["peer_median_ps"], "db_last_quarter": _PG["db_last_quarter"], "n_stale": _PG["n_stale"], "stale": _PG["stale"],
       "peers": {k: {"ps": v, "d": _PSJ["as_of"]} for k, v in _PG["peers"].items()}}
CDN = "https://t1.kakaocdn.net/kakaocorp/admin/ir/results-announcement/"
FS = CDN + "6115.pdf"          # Fact Sheet 3Q26（PDF；2025.03.31 起各季，持續營業口徑）
PRES = CDN + "6132.pdf"        # IR Presentation 3Q26
ER = CDN + "6114.pdf"          # Earnings Release 3Q26
KC = "https://www.kakaocorp.com/page/detail/"
PR = {"3Q26": KC + "12190", "2Q26": KC + "12096", "1Q26": KC + "12023", "4Q25": KC + "11931", "FY24": KC + "11465", "3Q25": KC + "11806"}
SPLIT = KC + "12116"
BUYBACK = KC + "12191"
STOCKINFO = "https://www.kakaocorp.com/ir/stockInformation"
SA = "https://stockanalysis.com/quote/krx/035720/"
QS = ["1Q25", "2Q25", "3Q25", "4Q25", "1Q26", "2Q26", "3Q26"]
N = None
M = 1000.0
def m(*v): return [None if x is None else round(x / M, 3) for x in v]
SRC_Q = FS + "（Kakao IR Fact Sheet 3Q26，Consolidated Income Statement 表，各季欄）"
QDATA = {  # 十億韓元
    "rev":      m(1747886, 1917470, 1962231, 2041939, 1942077, 2098456, 2086719),
    "platform": m(993228, 1055112, 1059673, 1199525, 1153001, 1230259, 1235009),
    "talkbiz":  m(582772, 572702, 561745, 653355, 629986, 643214, 632909),
    "ads":      [N, N, 353.0, 400.0, 360.0, 399.9, 391.5],    # Talk Biz 廣告與訂閱（Ads & Subscription）；3Q25–1Q26 簡報圖表讀值，2Q26、3Q26 新聞稿
    "comm":     [N, N, None, None, None, None, None],         # 由 talkbiz − ads 計（Derived，見 build）
    "pothers":  m(410456, 482410, 497928, 546170, 523015, 587046, 602100),
    "content":  m(754658, 862358, 902558, 842414, 789076, 868197, 851710),
    "music":    m(438418, 517934, 565435, 525994, 485457, 558413, 508349),
    "story":    m(241148, 250220, 241282, 220642, 211191, 210727, 200607),
    "media":    m(75092, 94204, 95841, 95778, 92428, 99056, 142755),
    "labor":    m(425633, 438874, 428630, 455089, 444909, 448007, 446196),
    "cogs":     m(658668, 678531, 698012, 739663, 701165, 745924, 789957),
    "outs":     m(190211, 217785, 245156, 237852, 208163, 223072, 240799),
    "mkt":      m(74783, 78908, 91626, 109177, 72541, 96582, 89669),
    "da":       m(193496, 209046, 194888, 192353, 196815, 191535, 188833),
    "finop":    m(19859, 30591, 13953, 26617, 50609, 45690, 28437),
    "misc":     m(57869, 59834, 66179, 65158, 56477, 70631, 62547),
    "opex":     m(1620518, 1713570, 1738444, 1825910, 1730679, 1821440, 1846437),
    "oi":       m(127368, 203900, 223786, 216029, 211398, 277016, 240282),
    "onoi":     m(102735, 74353, 41153, 90345, 54100, 98068, 18084),
    "onoe":     m(26029, 55735, 37633, 245545, 17617, 70475, 46305),
    "fininc":   m(95894, 49770, 48263, 145902, 86437, 71379, 70390),
    "finexp":   m(100717, 56820, 41361, 144676, 43782, 43490, 59638),
    "eqm":      m(35624, 24395, 20145, 12572, 41987, 31313, 730),
    "pbt":      m(234875, 239864, 254353, 74626, 332523, 363811, 223543),
    "tax":      m(-5377, 23166, 78493, 43684, 45978, 167887, 45380),
    "ni_c":     m(240252, 216698, 175860, 30943, 286545, 195925, 178163),
    "ni_d":     m(-39918, -44883, 17003, -77995, -59708, -177944, -484),
    "ni":       m(200334, 171815, 192863, -47052, 226836, 17980, 177679),
    "ni_p":     m(171852, 161247, 124924, 33469, 171696, 16332, 158854),
    "ni_nci":   m(28482, 10568, 67939, -80521, 55140, 1648, 18825),
    "oi_core":  [N, N, 146.0, 174.0, 174.0, 183.0, 182.0],    # Kakao 單體（不含 AI）營業利益
    "oi_sub":   [N, N, 123.0, 88.0, 92.0, 151.0, 122.0],      # 子公司營業利益
    "oi_ai":    [N, N, -46.0, -46.0, -55.0, -57.0, -64.0],    # AI（含於 Kakao 單體）營業損益
    "capex":    [N, N, 183.0, 193.0, 118.0, 184.0, 186.0],    # 資本支出＝有形＋無形（簡報 p.23）
    "mau_kr":   [49.099, 49.298, 49.468, 49.500, 49.575, 49.631, 49.677],   # KakaoTalk 韓國月活（百萬）
    "emp":      [N, 16384, 16189, 15856, 14090, 14046, 14037],
}
QLAB = {"rev": "合併營收（持續營業）", "platform": "Platform 營收", "talkbiz": "Platform：Talk Biz 營收", "ads": "Talk Biz：廣告與訂閱（Ads & Subscription）營收", "comm": "Talk Biz：商務（Commerce）營收",
        "pothers": "Platform：Platform Others（Mobility、Pay 等）營收", "content": "Content 營收", "music": "Content：Music 營收", "story": "Content：Story 營收", "media": "Content：Media 營收",
        "labor": "營業費用：人事費", "cogs": "營業費用：營業成本（Cost of Revenue）", "outs": "營業費用：委外與基礎設施", "mkt": "營業費用：行銷", "da": "營業費用：折舊攤銷（含使用權資產與無形資產）",
        "finop": "營業費用：金融業務費用", "misc": "營業費用：其他", "opex": "營業費用合計", "oi": "營業利益", "onoi": "營業外：其他收益", "onoe": "營業外：其他費用", "fininc": "金融收益", "finexp": "金融費用",
        "eqm": "權益法損益（淨額）", "pbt": "稅前利益（持續營業）", "tax": "所得稅費用", "ni_c": "持續營業淨利", "ni_d": "停業單位損益", "ni": "合併淨利（含非控制權益）", "ni_p": "歸屬母公司淨利", "ni_nci": "歸屬非控制權益淨利",
        "oi_core": "營業利益：Kakao 單體（不含 AI）", "oi_sub": "營業利益：子公司", "oi_ai": "營業損益：AI（含於 Kakao 單體）", "capex": "資本支出（有形＋無形）", "mau_kr": "KakaoTalk 韓國月活（月平均）", "emp": "員工數（合併）"}
QUNIT = {"mau_kr": "百萬人", "emp": "人"}
QSRC = {"ads": PRES + "（p.16 圖表讀值；3Q25–1Q26 無標示數字）；2Q26、3Q26 取新聞稿 " + PR["2Q26"] + "、" + PR["3Q26"], "oi_core": PRES + "（p.22）", "oi_sub": PRES + "（p.22）", "oi_ai": PRES + "（p.22）",
        "capex": PRES + "（p.23）", "mau_kr": PRES + "（p.25；1Q25–2Q25 取同表）", "emp": FS + "（Number of Employees 表）"}
QTAG = {"ads": "Derived", "comm": "Derived", "oi_core": "Interested-party", "oi_sub": "Interested-party", "oi_ai": "Interested-party", "mau_kr": "Interested-party", "capex": "Verified"}
QINC = {"oi_core": "管理層自訂內部分部口徑（未經審計）", "oi_sub": "管理層自訂內部分部口徑", "oi_ai": "管理層自訂：AI 損益歸屬為內部劃分", "mau_kr": "公司自揭 KPI（口徑為 App 月平均）"}
QBASIS = {"rev": "K-IFRS 合併；持續營業：Kakao Games（2026-06-19 起不再合併）與 Kakao Healthcare（2026 年第 1 季出售）改列停業單位，1Q25 起重編；與當時原報（例 4Q25 原報營收 2,133.2）不同",
          "ni_d": "停業單位（Kakao Games、Kakao Healthcare）；2Q26 含處分相關損失", "ni": "含非控制權益；4Q25 含商譽減損 128.3、無形資產減損 104.9（簡報 p.22）"}

# 年度（IR 3Q26 簡報 p.12 營收彙編＝經公司後續重編口徑；營業利益取各年度原報）
YYR = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
YDATA = {
    "y_rev": ("合併營收（IR 簡報 p.12 彙編口徑；含 Kakao Games 與 Healthcare，與 FY2025A 持續營業口徑不連續）", [5911.0, 6799.0, 7557.0, 7864.0, 8099.0]),
    "y_oi": ("營業利益（各年度原報；FY2021 未取得）", [None, 580.5, 501.9, 491.5, 732.0]),
}
YSRC = {"y_rev": PRES + "（p.12）", "y_oi": "FY2022：" + KC + "9887；FY2023：smarttoday.co.kr/ko-kr/articles/43715（媒體，第二來源）；FY2024：" + PR["FY24"] + "；FY2025：" + PR["4Q25"]}

_PS = PSP
_gr = RMG["growth_ratio"]
SINGLE = {
  "px": ("股價（收盤）", PXC["close"], "韓元", PXC["date"], "收盤（Yahoo Finance 日線，未還原股利）", f"software_ai/data/px/closes_{PX.DATE}.csv（{PXC['source']}）", "Verified", ""),
  "fx": ("韓元兌美元", PXFX["rate"], "韓元/US$", PXFX["date"], "收盤（Yahoo Finance 日線）", f"software_ai/data/px/closes_{PX.DATE}.csv（{PXFX['source']}）", "Verified", ""),
  "sh_listed": ("上市股數", 443.000510, "百萬股", "2026-11-29", "含庫藏股；Kakao IR 股價資訊頁", STOCKINFO, "Verified", ""),
  "sh": ("流通股數（扣庫藏）", 442.45, "百萬股", "2026-06-30", "第二來源（StockAnalysis 資產負債表）；法定申報封面股數未取得（DART 未查）", SA + "financials/balance-sheet/?p=quarterly", "Derived", ""),
  "cash": ("現金及約當現金", 8187.031, "十億韓元", "2026-09-30", "合併；含 Kakao Pay、Kakao Mobility 等子公司現金（非控制權益部分由 NCI 扣除）；Fact Sheet 現金定義（2Q26 為 8,662.6，StockAnalysis 同日為 8,178.1，口徑略異）", FS, "Verified", ""),
  "std": ("短期借款", 957.049, "十億韓元", "2026-09-30", "合併", FS, "Verified", ""),
  "ltd": ("長期借款", 409.005, "十億韓元", "2026-09-30", "合併", FS, "Verified", ""),
  "lease_cur": ("租賃負債：流動部分", 328.755, "十億韓元", "2026-09-30", "合併；Fact Sheet 3Q26 財務狀況表 328,755 百萬韓元（取代 2Q26 第二來源 334.755）", FS, "Verified", ""),
  "lease_lt": ("租賃負債：非流動部分", 1443.678, "十億韓元", "2026-09-30", "合併；Fact Sheet 3Q26 財務狀況表 1,443,678 百萬韓元；流動＋非流動＝1,772.4", FS, "Verified", ""),
  "nci": ("非控制權益（合併財務狀況表帳面值）", 3180.230, "十億韓元", "2026-09-30", "合併；主要為 Kakao Pay、Kakao Mobility、SM Entertainment 等子公司之少數股權（組成未逐項取得）；帳面值非市值", FS, "Verified", ""),
  "equity": ("權益合計（含非控制權益）", 14997.539, "十億韓元", "2026-09-30", "合併", FS, "Verified", ""),
  "dps": ("每股股利（FY2025）", 75, "韓元", "FY2025", "StockAnalysis 年度每股股利；公司股利公告未取得（第二來源）", SA + "statistics/", "Derived", ""),
  "capex_ttm": ("資本支出 TTM（4Q25–3Q26）", 681.0, "十億韓元", "4Q25–3Q26", "有形 157＋92＋161＋140 加無形 36＋26＋23＋46 的簡報讀數：193＋118＋184＋186", PRES + "（p.23）", "Derived", ""),
  "sbc_q": ("股票薪酬（五季平均：1Q25、2Q25、3Q25、1Q26、2Q26 現金流量表）", 10.075, "十億韓元/季", "1Q25–2Q26", "StockAnalysis 現金流量表 10.029、14.610、6.670、11.029、8.067（百萬韓元÷1000）；4Q25 欄缺；第二來源", SA + "financials/cash-flow-statement/?p=quarterly", "Derived", ""),
  "lease_cash_pct": ("租賃現金支出占營收（代理：租賃負債流動部分 ÷ TTM 營收）", 328.755 / 8169.19, "比例", "2026-09-30", "328.755 ÷ 8,169.2（TTM 4Q25–3Q26）＝4.02%；以租賃負債流動部分近似年度本金償還（利息未計）；舊版 4.10%（2Q26 流動部分 334.755）", FS, "Derived", ""),
  "beta_ss": ("β（StockAnalysis，5 年月）", 1.14, "倍", "2026-09-09", "頁面日期 2026-09-09（快取）；第二來源未取得（Yahoo 頁面達上限未取）", SA + "statistics/", "Verified", ""),
  "rf": ("無風險利率（韓國 10 年期國債）", PXRF["value"], "比例", PXRF["date"], "殖利率；" + (PXRF.get("note") or ""), f"software_ai/data/market_params_{PX.DATE}.json（{PXRF['source']}）", PXRF["tag"], ""),
  "rm_geo": ("歷史相對倍數基準（只用 PS 讀數：PSG 有效點 10 個，不足 12）", RMG["geo_base"], "倍", f"{RMG['window']['first'][:7]} 至 {RMG['window']['last'][:7]}", "本公司 ÷ 同業中位（NAVER、LYCORP、GOOGL、META、PINS、CYBERAGENT）；方法 v2；規格 docs/plan/歷史相對倍數_PS與PSG.md", RM_FILE + "（geo_base；base_source＝只有 PS）", "Derived", ""),
  "ks_mau": ("KakaoTalk 韓國月活（3Q26）", 49.677, "百萬人", "3Q26", "月平均", PRES + "（p.25）", "Interested-party", "公司自揭 KPI"),
  "opens": ("KakaoTalk 每人每日開啟次數（逾）", 50, "次/日", "3Q26", "公司稱「平均每日開啟 50 次以上」，為下限", PRES + "（p.6）", "Interested-party", "管理層向市場說明黏著度"),
  "ai_mau_tgt": ("AI 服務月活目標（2026 年底）", 10, "百萬人", "2026", "公司預期，非實績", PR["3Q26"], "Interested-party", "管理層預期"),
  "ai_loss": ("AI 營業損失（3Q26）", -64.0, "十億韓元", "3Q26", "內部分部：含於 Kakao 單體；3Q25 −46", PRES + "（p.22）", "Interested-party", "管理層自訂內部分部口徑"),
  "guid_rev": ("FY2026 營收成長指引（逾）", 0.10, "比例", "FY2026", "公司稱 2026 年營收成長 10% 以上；基準年口徑（原報 8,099 或重編 7,670）未載明", PRES + "（p.4、p.11）；https://www.inews24.com/view/1938954", "Interested-party", "管理層指引"),
  "guid_opm": ("FY2026 營業利益率指引", 0.10, "比例", "FY2026", "公司稱 2026 年營業利益率 10%", PRES + "（p.4、p.11）", "Interested-party", "管理層指引"),
  "cons_rev26": ("共識營業收入 FY2026E（平均）", 8290, "十億韓元", "2026-10-19", "S&P Global 經 StockAnalysis；頁面價格日 2026-10-19，財報前（3Q26 於 11-05 發布）", SA + "forecast/", "Interested-party", "賣方預估"),
  "cons_rev27": ("共識營業收入 FY2027E", 9000, "十億韓元", "2026-10-19", "同上", SA + "forecast/", "Interested-party", "賣方預估"),
  "cons_eps26": ("共識 EPS（non-GAAP）FY2026E", 1294.99, "韓元", "2026-10-19", "同上；non-GAAP 口徑", SA + "forecast/", "Interested-party", "賣方預估"),
  "cons_eps27": ("共識 EPS（non-GAAP）FY2027E", 1910, "韓元", "2026-10-19", "同上；頁面摘要列「1.91K」", SA + "forecast/", "Interested-party", "賣方預估"),
  "cons_tp": ("共識平均目標價", 49840, "韓元", "2026-10-19", "25 位分析師（S&P Global）；財報前；中位數 48,000，低 35,000、高 74,000", SA + "forecast/", "Interested-party", "賣方預估"),
  "tp_kis": ("券商目標價：Korea Investment & Securities（3Q26 預覽）", 53000, "韓元", "2026-10-21", "由 60,000 下調；買進維持；財報前", "https://sateconomy.co.kr/news/view/1065575859841808", "Interested-party", "賣方預估"),
  "buyback": ("庫藏股買回並註銷", 150.0, "十億韓元", "2026-11-05", "董事會決議，2026-11-06 起於 KOSPI 買進，股數與期限未定；資金來自 Kakao Investment 現金股利", BUYBACK, "Verified", ""),
  "split_ratio": ("人的分割比例（Kakao X : Kakao AI，淨資產帳面）", 0.611, "比例", "2026-11-05", "原 0.635 : 0.364，調整後約 0.611 : 0.388；臨時股東會 2027-01-15、分割基準日 2027-02-01、變更上市 2027-02-25（日期可能調整）；尚未交割，未入模型", BUYBACK, "Verified", ""),
  "kgames": ("Kakao Games 持股", 0.1468, "比例", "2026-06-19", "由 37.93% 降至 14.68%，2026-06-19 完成最大股東變更，自 2026 年第 2 季起列停業單位", "https://www.mt.co.kr/tech/2026/08/06/2026080611005238450", "Verified", ""),
  **{f"ps_{k.lower()}": (f"同業 P/S（TTM 營收口徑）：{k}", v["ps"], "倍", v["d"], f"{PSP['as_of']} 現價口徑；資料日早於現價日者於 Val 標逾期；Comparable 主腿", _PS["source"], "Derived", "") for k, v in _PS["peers"].items()},
  "ps_own": (f"本公司現行 P/S（{PXC['date']} 收盤 × 流通股 ÷ TTM 營收，持續營業口徑）", _PS["own_ps"], "倍", PXC["date"], "TTM 營收 8,169.2 十億韓元（重編）", _PS["source"], "Derived", ""),
}
NOTFOUND = ["年度 Platform／Content 分部營收 FY2021–FY2024（DART 事業報告書未查；4Q24 原報 Platform 1,049.1、Content 910.1 見研究包）", "FY2021 營業利益", "1Q25–2Q25 與 4Q24 的 Talk Biz 廣告／商務拆分（只有 3Q25 起的簡報圖表讀值）",
            "廣告曝光量、每次曝光營收、Talk DA 與 Business Message 各自金額（只有成長率）", "Mobility、Pay 各自營收（Platform Others 合計以外）", "AI 服務月活實績與每次互動 token 量（公司只給 2026 年底 1,000 萬目標）",
            "法定申報封面股數與庫藏股股數（DART 未查）；RSU、選擇權明細", "非控制權益組成（Kakao Pay、Kakao Mobility、SM Entertainment 各自帳面）", "權益法投資帳面價值（Kakao Bank 等）",
            "分部（Platform、Content）營業利益", "第二來源 β（Yahoo）", "FY2026／FY2027 營業利益與 EPS（GAAP）共識", "營運資金歷史比率（只有 StockAnalysis 6 季，含金融子公司）", "3Q26 財報後共識與目標價（只取得財報前）",
            "FY2026 指引的基準年口徑", "現金組成（待查）：Kakao Pay 證券客戶資金、受限現金與可上繳比例，缺哪個數字：合併現金 8,187 中客戶資金與受限金額"]


def facts_rows():
    rows = []
    def add(metric, val, unit, period, basis, src, tag, inc="", ret=None):
        rows.append([metric, val, unit, period, basis, src, ret or RET, tag, inc])
    for k, vals in QDATA.items():
        for q, v in zip(QS, vals):
            if v is None: continue
            add(QLAB[k], v, QUNIT.get(k, "十億韓元"), q, QBASIS.get(k, "K-IFRS 合併；持續營業口徑（1Q25 起重編）"), QSRC.get(k, SRC_Q), QTAG.get(k, "Verified"), QINC.get(k, "") if QTAG.get(k) == "Interested-party" else "")
    for k, (lab, vals) in YDATA.items():
        for y, v in zip(YYR, vals):
            if v is None: continue
            add(lab, v, "十億韓元", y, "原報／IR 彙編口徑，與持續營業口徑不連續", YSRC[k], ("Derived" if (k == "y_oi" and y == "FY2023") else "Verified"), "")
    MKT = {"px", "fx", "rf", "rm_geo", "ps_own"} | {k for k in SINGLE if k.startswith("ps_")}
    for k, (mt, v, u, p, b, s, t, i) in SINGLE.items():
        add(mt, v, u, p, b, s, t, i, RET_MKT if k in MKT else None)
    for nf in NOTFOUND:
        add(nf, "未找到", "—", "—", "不估計；模型以 Assumed 輸入並標明", "—", "Assumed", "")
    return rows


if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_kakao.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    rows = facts_rows()
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(rows)
    print("facts_kakao.csv", len(rows), "列")
