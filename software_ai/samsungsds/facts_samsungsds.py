# Samsung SDS（韓國 018260）事實總帳：研究包 facts_samsungsds.csv 與建置腳本共用（只放公司與市場事實；單位百萬韓元，除非另註）。
# 擷取方式：WebFetch 讀公司新聞稿、媒體報導與資料商頁面（摘要模型轉錄，非逐字人工核對）；DART（法定申報）於本環境未能取得，
# 因此「Verified」僅指公司自己發布的新聞稿數字或 S&P 資料商數字（第二來源），尚未與 DART 逐格核對，README 與研究包明寫。擷取日 2026-11-29。
# 用法：python3 software_ai/samsungsds/facts_samsungsds.py  → 寫 software_ai/samsungsds/data/facts_samsungsds.csv
import csv, os
HERE = os.path.dirname(os.path.abspath(__file__))
EXT = "2026-11-29"   # v0.3 新增列（BS3Q、CF3Q、IR3Q）擷取日 2026-12-19，寫在各列口徑
SRC = {
 "PR3Q": "https://www.samsungsds.com/en/news/fr-261030.html｜Samsung SDS 3Q26 Financial Results 新聞稿（2026-10-30；2026-10-28 預告式公告）",
 "PR3QK": "https://www.samsungsds.com/kr/news/ss-261029.html｜삼성SDS 3분기 잠정실적 보도자료（2026-10-29）",
 "PR2Q": "https://www.samsungsds.com/us/news/1295231_5933.html｜Samsung SDS 2Q26 Financial Results 新聞稿（2026-07-30）",
 "PR1Q": "https://www.samsungsds.com/us/news/fq-260427.html｜Samsung SDS 1Q26 Financial Results 新聞稿（2026-04-27）",
 "PRFY25": "https://www.samsungsds.com/en/news/financial-260126.html｜Samsung SDS 2025 Financial Results 新聞稿（2026-01）",
 "PR3Q25": "https://www.samsungsds.com/en/news/sdsf-251103.html｜Samsung SDS 3Q25 Financial Results 新聞稿（2025-10）",
 "PR2Q25": "https://www.samsungsds.com/en/news/sdsf-250728.html｜Samsung SDS 2Q25 Financial Results 新聞稿（2025-07-28）",
 "PR1Q25": "https://view.asiae.co.kr/en/article/2025042411425341006｜Asia Business Daily 2025-04-24（引 Samsung SDS 1Q25 業績）",
 "PRFY24": "https://www.samsungsds.com/en/news/2024results-250124.html｜Samsung SDS 2024 Financial Results 新聞稿（2025-01-23）",
 "PRFY23": "https://www.samsungsds.com/en/news/1283208_5252.html｜Samsung SDS 2023 Financial Results 新聞稿（2024-01）",
 "PRFY22": "https://www.samsungsds.com/kr/news/sds2022annual_performance.html｜삼성SDS 2022년 매출액 17조 2,347억 원 보도자료（2023-01）",
 "PRFY21": "https://www.samsungsds.com/kr/news/220127-SDS2021annualperformance.html｜삼성SDS 2021년 매출액 13조 6,300억 원 보도자료（2022-01-27）",
 "SAIS": "https://stockanalysis.com/quote/krx/018260/financials/income-statement/｜StockAnalysis（S&P Global）年度損益表（更新至 2026-06-30）",
 "SACF": "https://stockanalysis.com/quote/krx/018260/financials/cash-flow-statement/｜StockAnalysis（S&P Global）年度現金流量表（更新 2026-08-14）",
 "SAQ": "https://stockanalysis.com/quote/krx/018260/financials/?p=quarterly｜StockAnalysis（S&P Global）季損益（更新 2026-08-14）",
 "SABS": "https://stockanalysis.com/quote/krx/018260/financials/balance-sheet/?p=quarterly｜StockAnalysis（S&P Global）季資產負債表（更新 2026-08-14）",
 "SABS3": "https://stockanalysis.com/quote/krx/018260/financials/balance-sheet/?p=quarterly｜StockAnalysis（S&P Global）季資產負債表（2026-09-30 欄；擷取 2026-12-19）",
 "SACF3": "https://stockanalysis.com/quote/krx/018260/financials/cash-flow-statement/?period=quarterly｜StockAnalysis（S&P Global）季現金流量表（Q3 2026 欄；擷取 2026-12-19）",
 "IR3Q": "https://image.samsungsds.com/en/investor/ir_events/ear_rele/__icsFiles/afieldfile/2026/10/29/Samsung%20SDS%203Q26%20Earnings%20Release_1.pdf｜Samsung SDS 3Q26 Earnings Release（公司 IR 簡報，2026-10-29；擷取 2026-12-19）",
 "SAST": "https://stockanalysis.com/quote/krx/018260/statistics/｜StockAnalysis 統計頁（價格日 2026-09-18）",
 "SART": "https://stockanalysis.com/quote/krx/018260/financials/ratios/?p=quarterly｜StockAnalysis 季比率（市值、P/S）",
 "ALPHA": "https://alphasquare.co.kr/home/stock/stock-summary?code=018260｜AlphaSquare 個股摘要（2026-11-27 資料；季損益含非控制權益）",
 "ETODAY": "https://www.etoday.co.kr/market/mkt_stkinfo?varIssCd=018260｜eToday 個股（장종료 2026-11-27）",
 "ETFS": "https://etfshopping.com/stock/018260｜ETF쇼핑 個股（시세 기준일 2026-11-27）",
 "ZD3Q": "https://zdnet.co.kr/view?no=20261029104542｜ZDNet Korea 2026-10-29 3Q26 業績報導（引公司資料與 LS 證券）",
 "ZDCALL": "https://zdnet.co.kr/view?no=20261029171035｜ZDNet Korea 2026-10-29 3Q26 法說會報導",
 "MTNCALL": "https://news.mtn.co.kr/article/2026102915414270230｜머니투데이방송 2026-10-29 3Q26 法說會報導",
 "BIZ3Q": "https://news.bizwatch.co.kr/article/mobile/2026/10/29/0032｜Bizwatch 2026-10-29 3Q26 報導",
 "MTN2Q": "https://news.mtn.co.kr/news-detail/2026073016232699172｜머니투데이방송 2026-07-30 2Q26 報導",
 "INEWS1Q": "https://www.inews24.com/view/1962934｜inews24 2026-04 1Q26 法說會報導",
 "KKR": "https://www.smarttoday.co.kr/ko-kr/articles/106509｜스마트투데이 2026-04（KKR 可轉換債條件）",
 "KKRH": "https://www.koreaherald.com/article/10717848｜Korea Herald 2026-04-15（KKR 可轉換債條件）",
 "ALPHAD": "https://alphadistill.com/report/4059｜알파증류소 AI 分析師報告 2026-10-29（非券商；AI 產生）",
 "DAUM": "https://v.daum.net/v/20260417084926562｜Daum（Samsung SDS Paradox）2026-04-17（引 DART 關係人營收）",
 "CEOS": "https://ceoscoredaily.com/page/view/2026062316245296286｜CEO스코어데일리 2026-06-23（內部交易比重，個別報表口徑）",
 "BM": "market_params_20261202.json｜software_ai/data/market_params_20261202.json（rf 全批統一值）",
 "PXF": "closes_20261202.csv｜software_ai/data/px/closes_20261202.csv（現價與匯率全批統一值）",
}
CHK = ("同一數字互證：FY2025 營收 13,929,868 見 PRFY25 與 SAIS；FY2024 13,828,232 見 PRFY24 與 SAIS；FY2023 13,276,844 見 PRFY23 與 SAIS；"
       "FY2022 17,234,750 見 PRFY22 與 SAIS；FY2021 13,630,002 見 PRFY21 與 SAIS；2Q26 營收 3,717,774 見 PR2Q 與 SAQ／ALPHA；3Q26 營收 3,772,513 見 PR3Q 與 ALPHA；"
       "分部合計（IT 服務＋物流）等於合併營收，逐期核對於研究包第 3 節")
YRS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
# 年度合併（日曆年制；K-IFRS）：科目 → [FY2021..FY2025]（百萬韓元）；來源 SAIS／SACF（S&P Global 經 StockAnalysis，第二來源）
ANN = {
 "rev":   ([13630002, 17234750, 13276844, 13828232, 13929868], "PRFY21+SAIS", "營收"),
 "cogs":  ([11950183, 15338057, 11485062, 11821544, 11856442], "SAIS", "營業成本"),
 "gp":    ([1679819, 1896692, 1791783, 2006688, 2073426], "SAIS", "毛利"),
 "oi":    ([808100, 916100, 808200, 911100, 957100], "PRFY21,PRFY22,PRFY23,PRFY24,PRFY25", "營業利益（公司新聞稿口徑，取到十億位；資料商 SAIS 為 808,104／914,701／807,306／911,555／957,045，差 ≤ 1.4 十億）"),
 "pbt":   ([857542, 1132080, 985508, 1102762, 1075790], "SAIS", "稅前利益"),
 "tax":   ([224160, 2068, 284183, 313261, 293121], "SAIS", "所得稅（FY2022 僅 2,068，資料商原值）"),
 "nit":   ([633381, 1130013, 701326, 789501, 782669], "SAIS", "當期淨利（含非控制）"),
 "ni":    ([611171, 1099745, 693422, 756997, 759539], "SAIS", "歸屬母公司淨利"),
 "eps":   ([7901.35, 14217.74, 8964.71, 9786.62, 9819.48], "SAIS", "基本 EPS（韓元）"),
 "da":    ([442348, 512159, 612558, 606962, 629999], "SACF", "折舊攤銷（含使用權資產）"),
 "ocf":   ([980239, 1289793, 1460827, 1238045, 1203328], "SACF", "營業活動現金流"),
 "cx_p":  ([286573, 591917, 450710, 474721, 315346], "SACF", "資本支出：有形資產"),
 "cx_i":  ([32861, 60271, 29144, 52248, 43528], "SACF", "資本支出：無形資產"),
 "div":   ([187954, 188266, 250772, 215848, 233131], "SACF", "股利支付（含非控制股利）"),
 "lease": ([135078, 167282, 208155, 212157, 242169], "SACF", "債務償還（無有息借款，視為租賃負債本金償還）"),
 "cash":  ([4591185, 5029511, 5491232, 6024048, 6380232], "SABS", "現金及約當現金＋短期金融商品（期末）"),
}
SEGX = {  # 分部營收（公司新聞稿）：IT 服務、雲端（IT 服務之內）、物流；百萬韓元
 "it": [5637200, 5968200, 6105800, 6401400, 6543500],
 "cloud": [None, 1162700, 1880700, 2323500, 2680200],
 "log": [7992800, 11266600, 7171000, 7426800, 7386400],
}
SEG_SRC = {"it": "PRFY21,PRFY22,PRFY23,PRFY24,PRFY25", "cloud": "-,PRFY22,PRFY23,PRFY24,PRFY25", "log": "PRFY21,PRFY22,PRFY23,PRFY24,PRFY25"}
LOGOI = {"FY2024": 138600, "FY2025": 130000}   # 物流營業利益：FY2025 公司新聞稿 130.0 十億（−6.2% YoY）；FY2024 由 −6.2% 回推（Derived）
# 季（百萬韓元）：4Q25、1Q26、2Q26、3Q26；其中 3Q26 公司新聞稿只列營收與營業利益，淨利取資料商（含非控制）
QTR = {
 "rev": [3536803, 3352918, 3717774, 3772513],
 "oi": [226100, 78341, 231805, 240978],
 "nit": [187906, 91784, 184053, 180690],        # AlphaSquare：含非控制權益
 "ni": [182285, 92381, 179068, 176514],         # SAQ：歸屬母公司（3Q26 176,514：S&P 經 StockAnalysis；公司 3Q26 IR 簡報 177，互證；v0.3 補）
 "it": [1669000, 1610500, 1762500, 1681000],
 "cloud": [687500, 690900, 779400, 796100],
 "log": [1867800, 1742400, 1955300, 2091500],
}
# 半期（1H25、1H26）
H1 = {"rev": [7001754, 7070692], "oi": [498724, 310146], "it": [3278800, 3373000], "cloud": [1318100, 1470300], "log": [3723000, 3697700],
      "ni": [382098, 271449], "nit": [None, None]}
# 3Q26 分部細項（ZDNet 引公司資料，億韓元換算為百萬）
Q3_26 = {"si": 203500, "ito": 681400, "msp": 368200, "csp": 322600, "it_oi": 201400, "log_oi": 39600, "air_sea": 1152200, "nonop": 10300}
Q1_26 = {"si": 242700, "ito": 676900, "cloud": 690900}
Q2_26 = {"it_margin": 0.115, "log_margin": 0.015}
# 2026-06-30 資產負債表（SABS，百萬韓元；2026-09-30 資產負債表未取得）
BS26 = {"cash": 1556549, "sti": 6078899, "lti": 371638, "lease_cur": 283456, "lease_lt": 556187, "ltdebt": 1092678, "nci": 332538, "eq_common": 10310805, "apic": 1426017,
        "sh_out": 77.35, "sh_issued": 77.3778}
# 2026-09-30 資產負債表（v0.3 補；SABS3＝S&P Global 經 StockAnalysis 季表，擷取 2026-12-19；與公司 3Q26 IR 簡報互證：
#   現金＋短期金融商品 2,115,277＋5,164,589＝7,279,866 對簡報 Cash 7,280；總資產 14,750,271 對簡報 14,750）
BS3Q = {"cash": 2115277, "sti": 5164589, "lti": 452880, "lease_cur": 253587, "lease_lt": 490854, "ltdebt": 1097556, "nci": 332565, "eq_common": 10068307,
        "sh_out": 77.35, "sh_issued": 77.3778, "assets": 14750271}
# 3Q26 現金流（SACF3＝S&P Global 經 StockAnalysis 季現金流量表，擷取 2026-12-19）與 IR 簡報損益（IR3Q），百萬韓元
CF3Q = {"ocf": 277692, "cx_p": 97156, "cx_i": 10614, "lease": 66971, "fcf_sa": 180536, "da_sa": 168925, "inv_sec": 589408}
IR3Q = {"gp": 521000, "sga": 280000, "nonop": 10000, "pbt": 251000, "tax": 71000, "nit": 181000, "ni": 177000, "capex": 107000, "da": 103000, "cash_sti": 7280000, "assets": 14750000, "eq": 10401000}
BS25 = {"cash": 1558981, "sti": 4821251, "lease": 817092, "nci": 346793, "eq_common": 9916107}
CB = {"face": 1220000, "coupon": 0.025, "conv_px": 180000, "conv_sh": 6.777777, "maturity": "2032-04-30", "carry_0630": 1092678}
OTHER = {"px": 201500.0, "px_alt": 201000.0, "rf": 0.0378, "beta_raw": 1.28, "tp_daol": 270000, "tp_im": 270000, "tp_kis_jul": 290000, "tp_alphad": 245000,
         "oi27_ls": 1070000, "oi27_alphad": 1020000, "ni27_alphad": 790000, "ni27_hana": 854000, "ni27_im": 865000,
         "c3q_rev": 3659100, "c3q_oi": 244800, "c3q_ni": 204700, "rel_cons": 0.816, "rel_cons_prev": 0.803, "rel_sep": 0.8417, "se_share": 0.428,
         "tgt_oi27": 1000000, "dps25": 3190, "dps24": 2900, "capex25_media": 364800, "mw_now": 110, "mw_2029": 230, "mw_2031": 800, "dbo_mw_2031": 500, "dbo_rev_2031": 1000000,
         "ai_inv_total": 10000000, "ai_inv_infra": 5000000, "roe_now": 0.037, "roe_2028": 0.10, "roe_2030": 0.12}
PEERS = []   # 同業前瞻 P/E 未取得（Comparable 主腿用 P/S；P/E 對照列用「未找到」）


def rows():
    out = []
    def a(metric, v, unit, per, basis, src, tag, inc="", page=""):
        s = SRC[src] if src in SRC else src
        s += (f"（{page}）" if page else "")
        out.append([metric, v, unit, per, basis, s, EXT, tag, inc])
    sec_inc = "S&P Global 資料商（經 StockAnalysis）：第二來源，口徑與 DART 未逐格核對"
    for k, (vals, srcs, nm) in ANN.items():
        unit = "韓元" if k == "eps" else "百萬韓元"
        for i, (y, v) in enumerate(zip(YRS, vals)):
            s = srcs.split("+")[0] if k == "rev" else (srcs.split(",")[i] if "," in srcs else srcs)
            tag = "Verified" if (k in ("oi",) or (k == "rev")) else "Verified"
            a(nm, v, unit, f"{y}（{y[2:]}-01～12）", "K-IFRS 合併", s, tag, "" if k in ("oi",) else "資料商第二來源（S&P Global）；未與 DART 逐格核對")
    for nm, vals in SEGX.items():
        lab = {"it": "IT 服務", "cloud": "雲端（IT 服務之內）", "log": "物流"}[nm]
        for y, v, s in zip(YRS, vals, SEG_SRC[nm].split(",")):
            if v is None: continue
            a(f"分部營收：{lab}", v, "百萬韓元", f"{y}", "公司新聞稿（分部合計等於合併營收）", s, "Verified")
    a("分部營業利益：物流", LOGOI["FY2025"], "百萬韓元", "FY2025", "公司新聞稿（−6.2% YoY）", "PRFY25", "Verified")
    a("分部營業利益：物流", LOGOI["FY2024"], "百萬韓元", "FY2024", "由 FY2025 130.0 與 −6.2% 回推", "PRFY25", "Derived")
    a("分部營業利益：IT 服務（＝合併營業利益 − 物流）", 957100 - 130000, "百萬韓元", "FY2025", "兩分部合計等於合併（3Q26 已核對）", "PRFY25", "Derived")
    qs = ["4Q25（2025-10～12）", "1Q26（2026-01～03）", "2Q26（2026-04～06）", "3Q26（2026-07～09）"]
    qsrc = [("PRFY25", "PRFY25"), ("PR1Q", "PR1Q"), ("PR2Q", "PR2Q"), ("PR3Q", "PR3Q")]
    for k, nm, unit in (("rev", "季合併營收", "百萬韓元"), ("oi", "季合併營業利益", "百萬韓元"), ("it", "季分部營收：IT 服務", "百萬韓元"), ("cloud", "季分部營收：雲端", "百萬韓元"), ("log", "季分部營收：物流", "百萬韓元")):
        for q, v, (s, _) in zip(qs, QTR[k], qsrc):
            tag = "Derived" if (q.startswith("4Q25") and k in ("it", "cloud", "log")) else "Verified"
            basis = "4Q25＝FY2025 − 1Q25 − 2Q25 − 3Q25（公司新聞稿各季分部相減）" if tag == "Derived" else "公司新聞稿"
            a(nm, v, unit, q, basis, s, tag)
    for q, v in zip(qs, QTR["nit"]): a("季當期淨利（含非控制權益）", v, "百萬韓元", q, "資料商（AlphaSquare）；公司新聞稿未列淨利", "ALPHA", "Verified", "資料商第二來源：未與 DART 逐格核對")
    for q, v in zip(qs, QTR["ni"]): a("季歸屬母公司淨利", v if v is not None else "未找到", "百萬韓元", q, "資料商（S&P Global 經 StockAnalysis）", "SAQ", "Verified" if v is not None else "Derived", "資料商第二來源" if v is not None else "3Q26 未找到；模型以當期淨利 ×（1 − 非控制比率）推算")
    for k, v in (("rev", H1["rev"]), ("oi", H1["oi"]), ("it", H1["it"]), ("cloud", H1["cloud"]), ("log", H1["log"])):
        a(f"半期合併／分部 {k}", v[0], "百萬韓元", "1H25（2025-01～06）", "1Q25＋2Q25 相加", "PR2Q25", "Derived"); a(f"半期合併／分部 {k}", v[1], "百萬韓元", "1H26（2026-01～06）", "1Q26＋2Q26 相加", "PR2Q", "Derived")
    a("3Q26 分部：SI", Q3_26["si"], "百萬韓元", "3Q26", "公司資料（ZDNet 引用，億韓元換算）", "ZD3Q", "Interested-party", "公司自揭分部細項：媒體轉述，未取得公司原表")
    a("3Q26 分部：ITO", Q3_26["ito"], "百萬韓元", "3Q26", "同上", "ZD3Q", "Interested-party", "同上")
    a("3Q26 雲端：MSP", Q3_26["msp"], "百萬韓元", "3Q26", "同上（雲端 796.1 ＞ CSP＋MSP 690.8，差 105.3 分不出來；推測為 SaaS／生成式 AI，未證實；CSP、MSP 金額為 ZDNet 轉引 LS 證券）", "ZD3Q", "Interested-party", "同上")
    a("3Q26 雲端：CSP", Q3_26["csp"], "百萬韓元", "3Q26", "同上", "ZD3Q", "Interested-party", "同上")
    a("3Q26 分部營業利益：IT 服務", Q3_26["it_oi"], "百萬韓元", "3Q26", "營業利益率 12.0%（公司資料經 ZDNet）", "ZD3Q", "Interested-party", "同上")
    a("3Q26 分部營業利益：物流", Q3_26["log_oi"], "百萬韓元", "3Q26", "營業利益率 1.9%", "ZD3Q", "Interested-party", "同上")
    a("2Q26 分部營業利益率：IT 服務／物流", "11.5%／1.5%", "比率", "2Q26", "ZDNet 轉述（IT 3Q 較 2Q 改善 0.5 個百分點、物流 1.5%→1.9%）", "ZD3Q", "Interested-party", "同上")
    a("1Q26 分部：SI／ITO", f"{Q1_26['si']}／{Q1_26['ito']}", "百萬韓元", "1Q26", "inews24 轉述法說會", "INEWS1Q", "Interested-party", "公司自揭；媒體轉述")
    a("1Q26 一次性：退休給付準備金（退休金計算基準變更）", 112000, "百萬韓元", "1Q26", "一次性認列於營業利益；影響部門未說明", "INEWS1Q", "Interested-party", "公司法說：說明利潤下滑的一次性因素，歸屬由公司定義")
    a("3Q26 營業外損益", Q3_26["nonop"], "百萬韓元", "3Q26", "較 3Q25 458 億大幅減少，因匯兌損失", "ZD3Q", "Interested-party", "媒體引公司資料")
    a("3Q26 營收共識（財報前）", OTHER["c3q_rev"], "百萬韓元", "3Q26", "市場共識（財報前；ZDNet）", "ZD3Q", "Interested-party", "賣方分析師：財報前只作歷史對照")
    a("3Q26 營業利益共識（財報前）", OTHER["c3q_oi"], "百萬韓元", "3Q26", "同上", "ZD3Q", "Interested-party", "賣方分析師")
    for k, v in BS26.items():
        a(f"資產負債表／股數 {k}", v, "百萬股" if k.startswith("sh_") else "百萬韓元", "2026-06-30", "K-IFRS 合併（2026-09-30 資產負債表未取得）", "SABS", "Verified", "資料商第二來源：未與 DART 逐格核對；股數 77.35 為資料商「申報日股數」，封面股數未取得")
    for k, v in BS3Q.items():
        a(f"資產負債表／股數 {k}（2026-09-30）", v, "百萬股" if k.startswith("sh_") else "百萬韓元", "2026-09-30", "K-IFRS 合併（資料商季表；現金＋短期金融商品與總資產已與公司 IR 簡報互證）", "SABS3", "Verified", "資料商第二來源：未與 DART 逐格核對；股數 77.35 為資料商「申報日股數」")
    for k, v in CF3Q.items():
        a(f"3Q26 現金流 {k}", v, "百萬韓元", "3Q26（2026-07～09）", "K-IFRS 合併（資料商季現金流量表；lease＝債務償還，無有息借款，視為租賃本金）", "SACF3", "Verified", "資料商第二來源：未與 DART 逐格核對")
    for k, v in IR3Q.items():
        a(f"3Q26 IR 簡報 {k}", v, "百萬韓元", "3Q26（2026-07～09；cash_sti、assets、eq 為 2026-09-30）", "公司 IR 簡報（十億韓元取整；Cash 列＝現金＋短期金融商品，6-30 欄 7,635 等於資料商 1,556.5＋6,078.9）", "IR3Q", "Verified", "")
    a("可轉換債券（KKR）面額", CB["face"], "百萬韓元", "發行 2026-04（到期 2032-04-30）", "第 24 回無記名無擔保私募可轉債，票面與到期利率各 2.5%；無重設（refixing）、六年鎖定", "KKR", "Verified", "媒體引公司公告：條件以公司公告為準，未取得公告原文")
    a("可轉換債券轉換價", CB["conv_px"], "韓元", "2026-04", "基準股價的 118.265%", "KKR", "Verified")
    a("可轉換債券轉換股數", 6.777777, "百萬股", "2026-04", "占發行前已發行股數 8.76%", "KKR", "Verified")
    import importlib.util as _iu
    _sp = _iu.spec_from_file_location("swai_px", os.path.join(HERE, "..", "data", "tools", "px.py")); _PX = _iu.module_from_spec(_sp); _sp.loader.exec_module(_PX)
    _c, _r, _f = _PX.close("SAMSUNGSDS"), _PX.rf("KR"), _PX.fx("USDKRW")
    a("現價（KRX 收盤 %s）" % _c["date"], _c["close"], "韓元", _c["date"], "software_ai/data/px/closes_%s.csv（Yahoo Finance 018260.KS 日線收盤，未還原股利）" % _PX.DATE, "PXF", "Verified")
    a("美元兌韓元（%s）" % _f["date"], _f["rate"], "韓元", _f["date"], "software_ai/data/px/closes_%s.csv FX_USDKRW" % _PX.DATE, "PXF", "Verified")
    a("10 年期韓國國債殖利率（全批統一值）", _r["value"], "比率", _r["date"], "software_ai/data/market_params_%s.json（Trading Economics，非官方收盤）" % _PX.DATE, "BM", "Interested-party", "單一來源，無官方收盤值可核")
    a("Beta（5Y，資料商）", OTHER["beta_raw"], "倍", "2026-09-18", "StockAnalysis", "SAST", "Verified")
    a("賣方目標價：大和（Daol）", OTHER["tp_daol"], "韓元", "2026-10-29", "ZDNet 報導；單家", "ZD3Q", "Interested-party", "賣方分析師：評等與交易業務誘因")
    a("賣方目標價：iM 證券", OTHER["tp_im"], "韓元", "2026-10-29", "ZDNet 報導；單家", "ZD3Q", "Interested-party", "同上")
    a("賣方目標價：韓國投資證券（財報前）", OTHER["tp_kis_jul"], "韓元", "2026-07-13", "財報前，只作歷史對照", "https://view.asiae.co.kr/article/2026071316583384410｜Asia Business Daily 2026-07-13", "Interested-party", "同上")
    a("AI 分析師報告目標價（非券商）", OTHER["tp_alphad"], "韓元", "2026-10-29", "AlphaDistill AI 分析師；不當作賣方共識", "ALPHAD", "Interested-party", "AI 產生的第三方報告：口徑與方法未揭露")
    a("FY2027 營業利益預估：LS 證券", OTHER["oi27_ls"], "百萬韓元", "2026-10-29", "ZDNet 報導（較其 FY2026 預估 +32.6%）", "ZD3Q", "Interested-party", "賣方分析師")
    a("FY2027 營業利益預估：AlphaDistill", OTHER["oi27_alphad"], "百萬韓元", "2026-10-29", "AI 分析師；由 1.22 兆下調", "ALPHAD", "Interested-party", "AI 產生")
    a("FY2027 淨利預估：Hana／iM／AlphaDistill", "854,000／865,000／790,000", "百萬韓元", "2026-10-29", "引 AlphaDistill 頁", "ALPHAD", "Interested-party", "賣方分析師與 AI 分析師")
    a("公司 FY2027 營業利益目標", OTHER["tgt_oi27"], "百萬韓元", "FY2027", "「1 兆韓元以上」（法說會口頭）", "MTNCALL", "Interested-party", "管理層口頭目標：維持市場信心的誘因，未經查核")
    a("公司 FY2027 IT 服務營收目標", "兩位數成長", "—", "FY2027", "法說會口頭", "MTNCALL", "Interested-party", "管理層口頭目標")
    a("公司 FY2027 物流營收", "與 FY2026 持平或小幅增加", "—", "FY2027", "法說會口頭", "MTNCALL", "Interested-party", "管理層口頭")
    a("公司 4Q26 IT 服務營收", "較 3Q26 增加 2,000 億韓元以上", "—", "4Q26", "法說會口頭", "MTNCALL", "Interested-party", "管理層口頭")
    a("公司 2026 雲端營收成長（4/27 法說）", "中個位數（4～6%）", "—", "FY2026", "1Q26 法說會口頭；實績 9M26 雲端 +13.7%（Derived）", "INEWS1Q", "Interested-party", "管理層口頭")
    a("AI 基礎設施容量", OTHER["mw_now"], "MW", "2026-07", "公司：現 110MW → 2029 年 230MW → 2031 年 800MW 以上（含 DBO）", "MTN2Q", "Interested-party", "管理層目標：展示 AI 投資進度的誘因")
    a("DBO 累計容量目標", OTHER["dbo_mw_2031"], "MW", "2031", "公司：2031 年累計 500MW，達成後年營收 1 兆韓元以上", "MTNCALL", "Interested-party", "管理層目標")
    a("AI 中長期投資計畫（至 2031）", OTHER["ai_inv_total"], "百萬韓元", "2026–2031", "10 兆韓元：AI 基礎設施 5 兆（含直接資本支出、股權投資、DBO）、AI 服務與平台 1 兆、新成長引擎與策略併購 4 兆", "PR1Q", "Interested-party", "管理層計畫：口徑含股權投資與併購，不等於資本支出")
    a("關係人營收占合併營收（FY2025）", OTHER["rel_cons"], "比率", "FY2025", "11.3712 兆 ÷ 13.9299 兆（媒體轉引 DART，第二來源；FY2024 為 80.3%）", "DAUM", "Derived", "媒體轉引 DART，第二來源；DART 原文未讀取")
    a("內部交易占個別報表營收（FY2025）", OTHER["rel_sep"], "比率", "FY2025", "個別報表口徑 84.17%；三星電子單一客戶占 42.8%（2.3368 兆 ÷ 5.4646 兆）", "CEOS", "Derived", "")
    a("每股股利（FY2025；FY2024）", f"{OTHER['dps25']}；{OTHER['dps24']}", "韓元", "FY2025；FY2024", "董事會通過 +10%；三年 30% 配息政策（2024 公告）", "PRFY25", "Verified")
    a("ROE：現況與公司目標", f"{OTHER['roe_now']:.1%}（1Q26）；2028 年 10%、2030 年 12%", "比率", "2026", "法說會口頭", "INEWS1Q", "Interested-party", "管理層目標")
    a("FY2025 資本支出（媒體口徑）", OTHER["capex25_media"], "百萬韓元", "FY2025", "Daum 轉述；與 SACF 有形＋無形 358.9 十億不同口徑", "DAUM", "Interested-party", "媒體轉述")
    a("token 量、代理任務量、FabriX／Brity 營收與付費用戶數", "未找到", "—", "—", "公司僅揭露 Brity Works 累計公部門用戶 33 萬、FabriX 集團用戶約 9 萬（口頭）", "ZDCALL", "Derived", "")
    a("SI／ITO 年度營收（FY2025 以前）", "未找到", "—", "—", "公司新聞稿只列 IT 服務與雲端；SI、ITO 僅 1Q26、3Q26 找到", "PRFY25", "Derived", "")
    a("DART 法定申報（事業報告書、季報）", "未取得", "—", "—", "DART 首頁可讀，但搜尋與文件頁未能以本環境工具取得；v0.3 改以公司 IR 簡報與資料商季表互證（現金＋短期金融商品、總資產一致）", "—", "Derived", "")
    return out

if __name__ == "__main__":
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    R = rows()
    with open(os.path.join(HERE, "data", "facts_samsungsds.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(R)
    print(f"facts_samsungsds.csv：{len(R)} 列")
