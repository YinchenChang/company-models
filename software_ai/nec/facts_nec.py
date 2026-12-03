# NEC（日本電氣，東證 6701）事實總帳：研究包 facts_nec.csv 與建置腳本共用（只放公司與市場事實；單位百萬日圓，除非另註）。
# 擷取方式：WebFetch 讀 PDF／網頁後由摘要模型轉錄（非逐字人工核對）；同一數字在兩份文件互見者已互證（見 CHK）。擷取日 2026-11-29。
# 會計年度 3 月制；FY2026＝2025-04-01～2026-03-31（公司英文稱 FY3/2026；本檔以結束年命名）。2025-04-01 起 1 拆 5 股票分割，本檔每股數字一律為分割後口徑。
# 報告分部（2026-04 起新口徑，Q1 FY2027 起適用）：IT Services（Domestic、International）、Social Infrastructure（Aerospace/National Security、Submarine Systems、Network Infrastructure）、Others；分部利益為非 GAAP 營業利益。
# 用法：python3 software_ai/nec/facts_nec.py  → 寫 software_ai/nec/data/facts_nec.csv
import csv, os, importlib.util
HERE = os.path.dirname(os.path.abspath(__file__))
# G14：現價、rf 讀全批統一資料檔（software_ai/data/tools/px.py），不寫死；匯率仍為公司 1H27 平均匯率（期間平均，維持原定義）
_s = importlib.util.spec_from_file_location("swai_px", os.path.join(HERE, "..", "data", "tools", "px.py")); PX = importlib.util.module_from_spec(_s); _s.loader.exec_module(PX)
_PXC, _RFC = PX.close("NEC"), PX.rf("JP")
EXT = "2026-11-29"
SRC = {
 "TS26": "https://group.nec/assets/global/en/about/ir/library/pdf/260428/2804-01-01.pdf｜NEC 2026年3月期 決算短信〔IFRS〕(連結)（2026-04-28）",
 "FAR26": "https://group.nec/assets/global/en/about/ir/far/pdf/fy2026-03.pdf｜NEC FY2026 連結財務報表與附註（IFRS，法定申報口徑）",
 "SA_IS": "https://stockanalysis.com/quote/tyo/6701/financials/｜StockAnalysis NEC 年度損益（S&P Global；FY2022–FY2024 第二來源，每股數字為分割後調整）",
 "SA_CF": "https://stockanalysis.com/quote/tyo/6701/financials/cash-flow-statement/｜StockAnalysis NEC 年度現金流（S&P Global；2026-07-29 更新）",
 "SA_BS": "https://stockanalysis.com/quote/tyo/6701/financials/balance-sheet/｜StockAnalysis NEC 年度資產負債表（S&P Global）",
 "SA_QBS": "https://stockanalysis.com/quote/tyo/6701/financials/balance-sheet/?p=quarterly｜StockAnalysis NEC 季度資產負債表（S&P Global）",
 "SA_QIS": "https://stockanalysis.com/quote/tyo/6701/financials/?p=quarterly｜StockAnalysis NEC 季度損益（S&P Global；Q2 FY2027 已含）",
 "SA_QCF": "https://stockanalysis.com/quote/tyo/6701/financials/cash-flow-statement/?p=quarterly｜StockAnalysis NEC 季度現金流（S&P Global）",
 "P2": "https://group.nec/assets/global/en/about/ir/library/pdf/261028/261028-01.pdf｜NEC 2Q FY3/27 決算說明資料（2026-10-28）",
 "P1": "https://group.nec/assets/global/en/about/ir/library/pdf/260729/260729-01.pdf｜NEC 1Q FY3/27 決算說明資料（2026-07-29）",
 "QA2": "https://group.nec/assets/global/en/about/ir/library/pdf/261028/261028-02.pdf｜NEC 2Q FY3/27 Q&A 逐字稿摘要（2026-10-28）",
 "QA1": "https://group.nec/assets/global/en/about/ir/library/pdf/260729/260729-02.pdf｜NEC 1Q FY3/27 Q&A 逐字稿（2026-07-29）",
 "SEGCH": "https://www.nec.com/en/press/202607/images/1001-01-01.pdf｜NEC 報告分部變更公告（2026-07-10；FY2025、FY2026 新口徑重編與季度）",
 "HIST": "https://group.nec/assets/global/ja/about/ir/library/pdf/historical-financial20260729-data.pdf｜NEC Historical Financial Data（2026-07-29；摘要轉錄，欄位對應有誤處不採用）",
 "KB": "https://s.kabutan.jp/news/k202610280037/｜株探 NEC 中間期決算（2026-10-28；稅前利益 142.2、股利 20 日圓）",
 "QT": "https://quartr.com/events/nec-6701-q2-2027_Fk9H0qhC｜Quartr NEC Q2 FY2027 摘要（2026-10-28；毛利、販管費、投資現金流）",
 "IRB": "https://irbank.net/E01765/bs｜IRBANK NEC 資產負債表（2026-09 半期報告書；有利子負債、現金、總資產、自有資本）",
 "EDB": "https://edinetdb.jp/company/E01765/earnings/FY2027-Q2｜EDINET DB NEC（2026-11-29 更新；EPS、員工、對照）",
 "IRB0": "https://irbank.net/E01765｜IRBANK NEC 決算概要（員工數 連結 101,800 人；日期未標）",
 "TRD": "https://www.traders.co.jp/stocks/61_6701/historical｜Traders Web 6701 日足（2026-11-27 收盤 4,659；15 分鐘延遲標示頁）",
 "SAS": "https://stockanalysis.com/quote/tyo/6701/statistics/｜StockAnalysis NEC 統計頁（價 2026-11-13、β 0.32、分析師目標價 6,307.69；頁面更新 2026-11-15）",
 "YH": "Yahoo 統計頁（NEC，5Y 月 β 0.34；獨立核對轉達，URL 與頁面日期未提供）",
 "FJB": "富士通（6702）5Y β 0.74（獨立核對轉達，資料商、URL 與頁面日期未提供）",
 "MOF": "https://www.mof.go.jp/english/policy/jgbs/reference/interest_rate/jgbcme.csv｜財務省 JGB 利率 CSV（10 年期 2026-11-26 2.704%；v0.1 統一值）",
 "PXF": "https://github.com/YinchenChang/company-models/blob/main/software_ai/data/px/closes_%s.csv｜全批統一收盤價資料檔（Yahoo Finance 日線）" % PX.DATE,
 "MPF": "https://github.com/YinchenChang/company-models/blob/main/software_ai/data/market_params_%s.json｜全批統一無風險利率資料檔（日本財務省）" % PX.DATE,
}
CHK = ("同一數字互證：FY2026 營收 3,582,733 見 TS26 與 FAR26 與 SA_IS；FY2026 營業利益 359,913 見 TS26 與 SA_IS；1H FY2027 營收 1,753,857 見 QT 與 P2（1,753.9）；"
       "1H FY2027 營業利益 146,154＝SA_QIS 兩季相加 58,770＋87,384，對 P2 146.2；1H 非 GAAP 營業利益 188.3 見 P2 與 QT；FY2026 分部營收 2,736.1＋708.4＋138.3 見 SEGCH 與 P1")
YRS = ["FY2022", "FY2023", "FY2024", "FY2025", "FY2026"]
# 年度合併（IFRS；百萬日圓；每股為分割後口徑）：科目 → ([FY2022..FY2026], 各年來源, 名稱)
ANN = {
 "rev":   ([3014095, 3313018, 3477262, 3423431, 3582733], "SA_IS,SA_IS,SA_IS,TS26,TS26", "營收（売上収益）"),
 "cogs":  ([2127682, 2354770, 2471404, 2362875, 2401437], "SA_IS,SA_IS,SA_IS,FAR26,TS26", "營業成本（FY2022–FY2024 為營收減毛利的 Derived）"),
 "gp":    ([886413, 958248, 1005858, 1060556, 1181296], "SA_IS,SA_IS,SA_IS,FAR26,TS26", "毛利"),
 "sga":   ([None, None, None, 777424, 805555], "SA_IS,SA_IS,SA_IS,FAR26,TS26", "販管費（FY2022–FY2024 未找到）"),
 "oi":    ([132525, 170447, 188012, 256497, 359913], "SA_IS,SA_IS,SA_IS,FAR26,TS26", "營業利益（IFRS）"),
 "pbt":   ([144436, 167671, 185011, 239771, 398175], "SA_CF,SA_CF,SA_CF,FAR26,TS26", "稅前利益（FY2022–FY2024 取自 S&P 現金流量表起始列）"),
 "tax":   ([None, None, None, 55107, 124851], "SA_CF,SA_CF,SA_CF,FAR26,TS26", "所得稅（FY2022–FY2024 未取得）"),
 "ni":    ([141277, 114500, 149521, 175183, 270228], "SA_IS,SA_IS,SA_IS,FAR26,TS26", "歸屬母公司淨利"),
 "eps":   ([103.71, 84.90, 112.25, 131.50, 202.95], "SA_IS,SA_IS,SA_IS,TS26,TS26", "基本 EPS（日圓，分割後；FY2022–FY2024 為 S&P 以公司原始 EPS ÷5 調整，EDINET DB 原始值 518.54／424.51／561.25 互證）"),
 "ocf":   ([147517, 152127, 271228, 344408, 438463], "SA_CF,SA_CF,SA_CF,FAR26,TS26", "營業活動現金流"),
 "cx_p":  ([56949, 56391, 75176, 126410, 70325], "SA_CF,SA_CF,SA_CF,FAR26,TS26", "資本支出：有形資產取得（現金）"),
 "cx_i":  ([14157, 21323, 24591, 24215, 21231], "SA_CF,SA_CF,SA_CF,FAR26,TS26", "資本支出：無形資產取得（現金）"),
 "da":    ([180539, 183298, 187700, 158437, 154502], "SA_CF,SA_CF,SA_CF,FAR26,TS26", "折舊攤銷（現金流量表；含使用權資產與併購無形資產攤銷）"),
 "rou":   ([None, None, None, 58469, 59407], "FAR26,FAR26,FAR26,FAR26,FAR26", "使用權資產折舊（附註 32 p.76；FY2022–FY2024 未取得）"),
 "div":   ([27259, 28522, 30655, 34682, 40043], "SA_CF,SA_CF,SA_CF,FAR26,TS26", "股利支付"),
 "bb":    ([0, 30547, 74, 98, 27329], "SA_CF,SA_CF,SA_CF,FAR26,TS26", "庫藏股取得"),
 "cash":  ([430778, 419462, 476490, 584615, 659034], "SA_BS,SA_BS,SA_BS,FAR26,TS26", "現金及約當現金"),
 "debt":  ([597376, 608481, 548644, 666359, 489215], "SA_BS,SA_BS,SA_BS,FAR26,TS26", "有利子負債（公司口徑，含租賃負債；＝債券與借款＋租賃負債）"),
 "lease": ([152703, 156820, 165700, 176631, 162142], "SA_BS,SA_BS,SA_BS,FAR26,FAR26", "租賃負債（流動＋非流動）"),
 "mi":    ([273139, 288907, 173910, 119493, 85309], "SA_BS,SA_BS,SA_BS,FAR26,FAR26", "非控制權益（期末）"),
 "eqo":   ([1513503, 1623817, 1915613, 1952018, 2196578], "SA_BS,SA_BS,SA_BS,FAR26,FAR26", "歸屬母公司權益（FY2022–FY2024＝總權益−非控制權益，Derived）"),
 "dps":   ([20, 22, 24, 28, 38], "SA_IS,SA_IS,SA_IS,SA_IS,TS26", "每股股利（日圓，分割後口徑）"),
 "fin_c": ([None, None, None, 16579, 18168], "FAR26,FAR26,FAR26,FAR26,TS26", "財務費用（FY2022–FY2024 未取得）"),
 "ngop":  ([None, None, None, 311300, 397200], "HIST,HIST,HIST,SEGCH,P1", "非 GAAP 營業利益（公司定義；0.1B 精度）"),
 "sh_iss": ([None, None, None, None, 1364.249315], "TS26,TS26,TS26,TS26,TS26", "期末發行股數（百萬股，含庫藏；分割後）"),
 "sh_tre": ([None, None, None, None, 37.905298], "TS26,TS26,TS26,TS26,TS26", "期末庫藏股（百萬股）"),
}
# 新口徑分部（2026-04 起；金額十億日圓，0.1B 精度，外部客戶營收；利益為非 GAAP 營業利益）：
# 子列 → {期間: (營收, 營業利益)}；期間 FY2025、FY2026、1H26、1H27（1H＝4～9 月）
SEG = {
 "Domestic":             {"FY2025": (2253.9, 255.3), "FY2026": (2301.0, 316.6), "1H26": (1012.6, 103.2), "1H27": (1020.7, 123.4)},
 "International":        {"FY2025": (422.8, 32.7),   "FY2026": (435.1, 42.8),   "1H26": (202.3, 20.0),   "1H27": (309.8, 36.9)},
 "Aerospace／National Security": {"FY2025": (376.5, 45.8), "FY2026": (478.4, 74.9), "1H26": (197.1, 23.7), "1H27": (235.2, 26.5)},
 "Submarine Systems":    {"FY2025": (48.7, -33.3),   "FY2026": (71.2, -18.5),   "1H26": (30.7, -9.8),    "1H27": (55.3, 7.3)},
 "Network Infrastructure": {"FY2025": (190.2, 25.5), "FY2026": (158.7, -2.9),   "1H26": (68.6, -0.1),    "1H27": (66.0, 2.6)},
 "Others":               {"FY2025": (131.4, 3.9),    "FY2026": (138.3, 4.6),    "1H26": (58.4, 0.4),     "1H27": (66.8, 5.4)},
}
SEG_ADJ = {"FY2025": -18.6, "FY2026": -20.2, "1H26": -10.0, "1H27": -13.8}    # 調整額（非 GAAP 營業利益）
SEG_TOT = {  # 公司揭露的分部合計（IT Services、Social Infrastructure；營收, 營業利益）
 "IT Services":           {"FY2025": (2676.7, 288.1), "FY2026": (2736.1, 359.3), "1H26": (1214.9, 123.3), "1H27": (1330.5, 160.4)},
 "Social Infrastructure": {"FY2025": (615.4, 38.0),   "FY2026": (708.4, 53.4),   "1H26": (296.4, 13.8),   "1H27": (356.5, 36.4)},
}
# 季度（十億日圓）：Q3 FY2026、Q4 FY2026、Q1 FY2027、Q2 FY2027
QTR = {
 "rev": [852538, 1160416, 819774, 934083], "oi": [66591, 174752, 58770, 87384], "ni": [69448, 127950, 49698, 66741],
 "eps": [52.09, 96.39, 37.47, 50.31], "ngop": [82.4, 187.4, 74.7, 113.6],
}
# 半期（百萬日圓；[1H FY2026, 1H FY2027]）
H1 = {
 "rev": [1569779, 1753857], "gp": [489251, 588741], "sga": [375522, 424224], "oi": [118570, 146154], "pbt": [None, 142200],
 "ni": [72830, 116439], "eps": [54.65, 87.78], "ocf": [177400, 18600], "cx_p": [13762, 43652], "da": [77176, 76052],
 "div": [18678, 29192], "ngop": [127500, 188298],
}
BRIDGE = {  # 非 GAAP 營業利益 → IFRS 營業利益調節（十億日圓；[1H FY2026, 1H FY2027, Q2 FY2027]）
 "M&A 無形資產攤銷": [13.0, 11.5, 5.8], "M&A 相關費用": [0.0, 7.7, 0.2], "結構改革與減損": [1.6, 23.0, 21.0], "股票薪酬": [1.0, 2.2, 1.5], "其他一次性（土地、事業損益）": [-6.7, -2.3, -2.3],
}
BS27 = {"cash": 435790, "debt": 774723, "ta": 4638930, "eqo": 2253990, "teq": 2334200, "mi": 80200, "lease_jun26": 189405, "iss": 1364.249315, "tre": 37.905298}
OTHER = {
 "px": _PXC["close"], "rf": _RFC["value"], "beta_raw": 0.32, "beta_raw2": 0.34, "beta_peer": 0.74, "emp": 101800, "psu": 2.214215, "rsu": 0.413129, "sbc_fy26": 3127,
 "tp_cons_avg": 6307.69, "tp_cons_n": 13,
 "guid_rev27": 3740000, "guid_ngop27": 460000, "guid_ngnp27": 310000, "guid_dps27": 40, "guid_fcf27": -90000,
 "guid_its27": (2795.0, 406.0), "guid_si27": (810.0, 104.0), "guid_oth27": (135.0, 4.0), "guid_adj27": -54.0,
 "guid_sub27": {"Domestic": (2175.0, 329.0), "International": (620.0, 77.0), "Aerospace／National Security": (555.0, 83.0), "Submarine Systems": (120.0, 7.0), "Network Infrastructure": (135.0, 14.0)},
 "blu_fy26": (705.0, 102.0), "blu_1h27": (388.8, 59.0), "blu_1h26": (306.7, 40.6), "blu_fy27": (840.0, 143.0), "blu_its_fy26": (638.3, 94.1), "blu_its_1h27": (358.3, 54.5), "blu_its_1h26": (276.7, 38.0),
 "fx_usd_h1": 159.75, "fx_usd_h1_py": 146.25, "dps_int": 20,
}
PEERS = [("FUJITSU", "Fujitsu（6702）", "IFRS"), ("HITACHI", "Hitachi（6501）", "IFRS"), ("NRI", "野村總研 NRI（4307）", "IFRS"), ("BIPROGY", "BIPROGY（8056）", "IFRS"), ("NSSOL", "NS Solutions（2327）", "J-GAAP"), ("TIS", "TIS（3626）", "IFRS")]


def rows():
    out = []
    def a(metric, v, unit, per, basis, src, tag, inc="", page=""):
        s = SRC[src] + (f"（{page}）" if page else "")
        out.append([metric, v if v is not None else "未找到", unit, per, basis, s, EXT, tag, inc])
    for k, (vals, srcs, nm) in ANN.items():
        unit = "日圓" if k in ("eps", "dps") else ("百萬股" if k.startswith("sh_") else "百萬日圓")
        for y, v, s in zip(YRS, vals, srcs.split(",")):
            if v is None and k in ("sh_iss", "sh_tre"): continue
            tag = "Verified"
            if s.startswith("SA_"): tag = "Derived"   # 資料商（S&P Global 經 StockAnalysis）第二來源，未對法定申報逐項核對：非 Verified
            if k == "ngop": tag = "Interested-party"
            if v is None: tag = "Derived"
            inc = "公司定義的非 GAAP 口徑（排除 M&A 無形資產攤銷、收購費用、結構改革、減損、股票薪酬等）：管理層呈現獲利的誘因" if k == "ngop" else ""
            a(nm, v, unit, f"{y}（{int(y[2:])-1}-04～{y[2:]}-03）", "IFRS 合併" + ("；每股為分割後口徑" if unit == "日圓" else "") + ("；資料商第二來源，未對法定申報核對" if s.startswith("SA_") else ""), s, tag, inc)
    inc_ng = "公司定義的非 GAAP 營業利益：管理層呈現獲利的誘因，口徑由公司定義，未經查核"
    for nm, d in SEG.items():
        for per, (rv, op) in d.items():
            a(f"分部外部營收：{nm}", round(rv * 1000), "百萬日圓", per, "2026-04 新口徑；0.1B 精度", "SEGCH" if per.startswith("FY") else "P2", "Verified")
            a(f"分部非 GAAP 營業利益：{nm}", round(op * 1000), "百萬日圓", per, "2026-04 新口徑；0.1B 精度", "SEGCH" if per.startswith("FY") else "P2", "Interested-party", inc_ng)
    for per, v in SEG_ADJ.items():
        a("分部非 GAAP 營業利益：調整額", round(v * 1000), "百萬日圓", per, "新口徑", "SEGCH" if per.startswith("FY") else "P2", "Interested-party", inc_ng)
    for nm, d in SEG_TOT.items():
        for per, (rv, op) in d.items():
            a(f"分部外部營收（公司揭露合計）：{nm}", round(rv * 1000), "百萬日圓", per, "子列加總與合計差 ≤ 0.1B（四捨五入）", "SEGCH" if per.startswith("FY") else "P2", "Verified")
            a(f"分部非 GAAP 營業利益（公司揭露合計）：{nm}", round(op * 1000), "百萬日圓", per, "同上", "SEGCH" if per.startswith("FY") else "P2", "Interested-party", inc_ng)
    for k, (v26, v27) in H1.items():
        unit = "日圓" if k == "eps" else "百萬日圓"
        src = "SA_QIS" if k in ("rev", "gp", "oi", "ni", "eps") else ("SA_QCF" if k in ("ocf", "cx_p", "da", "div") else ("QT" if k in ("sga",) else ("KB" if k == "pbt" else "P2")))
        tag = "Interested-party" if k == "ngop" else "Verified"
        a(f"半期合併 {k}", v26, unit, "1H FY2026（2025-04～09）", "IFRS", src, tag, inc_ng if k == "ngop" else "")
        a(f"半期合併 {k}", v27, unit, "1H FY2027（2026-04～09）", "IFRS", src, tag, inc_ng if k == "ngop" else "")
    for j, nm in enumerate(["3Q FY2026（2025-10～12）", "4Q FY2026（2026-01～03）", "1Q FY2027（2026-04～06）", "2Q FY2027（2026-07～09）"]):
        for k, unit in (("rev", "百萬日圓"), ("oi", "百萬日圓"), ("ni", "百萬日圓"), ("eps", "日圓")):
            a(f"季合併 {k}", QTR[k][j], unit, nm, "IFRS", "SA_QIS", "Verified")
        a("季非 GAAP 營業利益", round(QTR["ngop"][j] * 1000), "百萬日圓", nm, "公司非 GAAP", "SEGCH" if j < 2 else ("P1" if j == 2 else "P2"), "Interested-party", inc_ng)
    for nm, (b26, b27, bq2) in BRIDGE.items():
        a(f"非 GAAP → IFRS 營業利益調節：{nm}", round(b26 * 1000), "百萬日圓", "1H FY2026", "公司調節表", "P2", "Verified", "", "p.25")
        a(f"非 GAAP → IFRS 營業利益調節：{nm}", round(b27 * 1000), "百萬日圓", "1H FY2027", "公司調節表", "P2", "Verified", "", "p.25")
        a(f"非 GAAP → IFRS 營業利益調節：{nm}", round(bq2 * 1000), "百萬日圓", "2Q FY2027（7～9 月）", "公司調節表", "P2", "Verified", "", "p.25")
    for k, nm, u in (("cash", "現金及約當現金", "百萬日圓"), ("debt", "有利子負債（含租賃負債）", "百萬日圓"), ("ta", "總資產", "百萬日圓"), ("eqo", "歸屬母公司權益", "百萬日圓"), ("teq", "總權益", "百萬日圓"), ("mi", "非控制權益（總權益−歸屬母公司權益；Derived）", "百萬日圓")):
        a(f"資產負債表 2026-09-30：{nm}", BS27[k], u, "2026-09-30", "IFRS", "IRB" if k != "teq" and k != "mi" else "P2", "Verified" if k not in ("mi",) else "Derived", "", "p.27")
    a("租賃負債（2026-06-30；2026-09-30 未找到，作代理）", BS27["lease_jun26"], "百萬日圓", "2026-06-30", "流動 54,626＋非流動 134,779", "SA_QBS", "Verified")
    a("發行股數（含庫藏）", BS27["iss"], "百萬股", "2026-03-31", "決算短信封面；2026-09-30 封面值未找到", "TS26", "Verified", "", "p.1")
    a("庫藏股", BS27["tre"], "百萬股", "2026-03-31", "決算短信封面；1H FY2027 現金流無庫藏股取得，視為持平", "TS26", "Verified", "", "p.1")
    a("PSU 未行使權利數", OTHER["psu"], "百萬股", "2026-03-31", "附註 30；現金與股票混合給付", "FAR26", "Verified", "", "p.64")
    a("RSU 未行使權利數", OTHER["rsu"], "百萬股", "2026-03-31", "附註 30", "FAR26", "Verified", "", "p.65")
    a("股票薪酬費用（PSU 2,595＋RSU 532）", OTHER["sbc_fy26"], "百萬日圓", "FY2026", "附註 30 加總（Derived）", "FAR26", "Derived", "", "p.64-65")
    a("稅率：法定／有效（FY2025、FY2026）", "30.5%／23.0%、31.4%", "比率", "FY2025、FY2026", "附註 12", "FAR26", "Verified", "", "p.42-43")
    a("員工數（連結）", OTHER["emp"], "人", "最近年度（日期未標）", "IRBANK 彙整；法定申報原文未取得", "IRB0", "Interested-party", "公司自揭 KPI：口徑與日期由公司與彙整頁定義，未核對原文")
    a("R&D 費用", 105239, "百萬日圓", "FY2026", "附註（FY2025 99,194）", "FAR26", "Verified", "", "p.35")
    a("BluStellar 營收／營業利益（全公司）", OTHER["blu_fy26"][0] * 1000, "百萬日圓", "FY2026", f"營業利益 {OTHER['blu_fy26'][1]} 十億日圓；IT Services 638.3／94.1，Social Infrastructure 66.7／7.9", "P2", "Interested-party", "公司自揭品牌 KPI：口徑由公司定義（跨既有產品改名彙整），非獨立產品線", "p.24")
    a("BluStellar 營收（全公司）", OTHER["blu_1h27"][0] * 1000, "百萬日圓", "1H FY2027", f"1H FY2026 306.7；營業利益 59.0（40.6）；占 Domestic IT 營收約 35%（27%）", "P2", "Interested-party", "公司自揭品牌 KPI", "p.24, 9")
    a("BluStellar 營收指引（全公司）", OTHER["blu_fy27"][0] * 1000, "百萬日圓", "FY2027（2026-10-28 指引）", f"營業利益 {OTHER['blu_fy27'][1]} 十億日圓", "P2", "Interested-party", "管理層指引", "p.24")
    a("AI 原生工程師目標", 30000, "人", "公司目標（日期未標）", "NEC 集團目標：30,000 名 AI-native 工程師（Q&A 摘要）", "QA1", "Interested-party", "管理層說法", "p.4")
    a("token 量、代理任務量、每任務 token、AI 營收金額、數值利用率、計費工時、時薪", "未找到", "—", "—", "公司未揭露", "P2", "Derived", "", "")
    a("FY2027 營收指引", OTHER["guid_rev27"], "百萬日圓", "FY2027（2026-04～2027-03）", "2026-10-28 上修（7 月 3,540,000；4 月 3,500,000）；含 CSG 併入", "P2", "Interested-party", "管理層指引：維持市場信心的誘因，未經查核", "p.13")
    a("FY2027 非 GAAP 營業利益指引", OTHER["guid_ngop27"], "百萬日圓", "FY2027", "7 月 430,000；4 月 420,000", "P2", "Interested-party", "管理層指引", "p.13")
    a("FY2027 非 GAAP 淨利指引", OTHER["guid_ngnp27"], "百萬日圓", "FY2027", "公司指引未提供 IFRS 營業利益與淨利（未找到）", "P2", "Interested-party", "管理層指引", "p.13")
    a("FY2027 每股股利指引", OTHER["guid_dps27"], "日圓", "FY2027", "中間 20（已宣告）；期末 20", "P2", "Interested-party", "管理層指引", "p.13")
    a("FY2027 自由現金流指引", OTHER["guid_fcf27"], "百萬日圓", "FY2027", "含 CSG 收購現金（期初 7 月指引 +300,000）", "P2", "Interested-party", "管理層指引", "p.13")
    for nm, (rv, op) in OTHER["guid_sub27"].items():
        a(f"FY2027 指引：{nm}", rv * 1000, "百萬日圓", "FY2027（2026-10-28）", f"非 GAAP 營業利益 {op} 十億日圓", "P2", "Interested-party", "管理層指引", "p.15-16")
    a("FY2027 指引：Others／調整額", OTHER["guid_oth27"][0] * 1000, "百萬日圓", "FY2027（2026-10-28）", f"Others 非 GAAP 營業利益 {OTHER['guid_oth27'][1]}；調整額 {OTHER['guid_adj27']}（含約 30,000 備抵；公司說明）", "P2", "Interested-party", "管理層指引", "p.14")
    a("中期目標（FY2031）", "非 GAAP 營業利益率 ≥15%、營業利益為 FY2026 的 2 倍、非 GAAP EPS 年複合 ≥15%", "—", "FY2031", "公司目標（Quartr 摘要；有價證券報告書 FY2030 寫法不一致，未核對原文）", "QT", "Interested-party", "管理層目標", "")
    a("現價（%s 收盤；v0.2 基準）" % _PXC["date"], OTHER["px"], "日圓", _PXC["date"], "software_ai/data/px/closes_%s.csv 代號 NEC（Yahoo Finance 6701.T 日線收盤；單一來源）" % PX.DATE, "PXF", "Verified")
    a("現價（2026-11-27 收盤；v0.1 基準，對照）", 4659, "日圓", "2026-11-27", "TSE 收盤（Traders Web；單一來源，StockAnalysis 歷史頁停在 2026-10-20、統計頁停在 2026-11-13＝4,315）", "TRD", "Verified")
    a("現價（2026-11-13 收盤；對照）", 4315, "日圓", "2026-11-13", "StockAnalysis 統計頁與 Traders Web 日足互證", "SAS", "Verified")
    a("10 年期日本公債殖利率（v0.2 統一值）", OTHER["rf"], "比率", _RFC["date"], "財務省 JGB 利率 CSV 10 年欄（software_ai/data/market_params_%s.json）" % PX.DATE, "MPF", "Verified")
    a("10 年期日本公債殖利率（v0.1 統一值，對照）", 0.02704, "比率", "2026-11-26", "財務省 CSV（官方）", "MOF", "Verified")
    a("Beta（5Y，資料商）", OTHER["beta_raw"], "倍", "2026-11-15", "StockAnalysis 統計頁（來源 1）", "SAS", "Verified")
    a("Beta（5Y 月 β，Yahoo）", OTHER["beta_raw2"], "倍", "頁面日期不明", "Yahoo 統計頁（來源 2；獨立核對提供，本版未自行重取）", "YH", "Verified")
    a("Beta（富士通 6702，5Y；同業參照）", OTHER["beta_peer"], "倍", "頁面日期不明", "獨立核對提供，資料商未標；只作 Sens 高案參照", "FJB", "Analogy")
    a("賣方目標價平均（13 家）", OTHER["tp_cons_avg"], "日圓", "頁面更新 2026-11-15（含財報後，但現價大跌前後的更新日未標）", "StockAnalysis 統計頁（S&P Global）：共識 Strong Buy", "SAS", "Interested-party", "賣方分析師：評等與交易業務誘因，目標價傾向跟隨股價")
    a("前瞻 P/E（資料商）", 17.20, "倍", "頁面更新 2026-11-15", "StockAnalysis 統計頁（含賣方預估）；只作對照", "SAS", "Interested-party", "資料商前瞻倍數含賣方預估")
    a("股票分割", "1 拆 5", "—", "2025-04-01 生效（除權基準 2025-03-28 至 03-31）", "公司原始每股數字由資料商與 EDINET DB 對照（FY2024 EPS 561.25＝112.25×5）", "SA_IS", "Verified")
    return out

if __name__ == "__main__":
    os.makedirs(os.path.join(HERE, "data"), exist_ok=True)
    R = rows()
    with open(os.path.join(HERE, "data", "facts_nec.csv"), "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f); w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"]); w.writerows(R)
    print(f"facts_nec.csv：{len(R)} 列")
