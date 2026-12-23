#!/usr/bin/env python3
"""Capcom（東證 9697）事實總帳：產生 data/facts_capcom.csv 與 data/facts_capcom.json（建置腳本讀 json）。
每列：id、指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
金額單位：百萬日圓（除非另註）。會計年度 3 月制：本檔以「結束年」標示，FY3/2026＝2025-04-01～2026-03-31（公司英文 IR 檔名把它叫 FY2025，
同一份公司文件對年度命名並不一致，故本模型一律寫 FY3/2026 或 FY2026＝結束年）。擷取日一律 2026-11-29。
重要限制：網路擷取經 WebFetch 摘要模型轉錄，PDF 原文未逐字人工核對；決算短信 2026Q2（H1 FY3/2027）當時抓取失敗，H1 數字取自轉載（gaming.net）與公司決算說明資料二源互核；2026-12-23 讀到原檔，股數、現金等已對原檔。
用法：python3 software_ai/capcom/facts_capcom.py
"""
import csv, json, os

HERE = os.path.dirname(os.path.abspath(__file__))
D = "2026-11-29"
CP = "https://www.capcom.co.jp/ir/english/data/pdf/"
RES_FY26 = CP + "result/2025/full/result_2025_full_01.pdf（決算短信 FY3/2026）"
EXP_FY26 = CP + "explanation/2025/full/explanation_2025_full_01.pdf（決算說明資料 FY3/2026）"
RES_Q1 = CP + "result/2026/1st/result_2026_1st_01.pdf（決算短信 2026Q1＝FY3/2027 第 1 季）"
RES_9M26 = CP + "result/2025/3rd/result_2025_3rd_01.pdf（決算短信 FY3/2026 第 3 季累計）"
RES_H126 = "https://www.capcom.co.jp/ir/data/pdf/result/2026/2nd/result_2026_2nd_01.pdf（決算短信 FY3/2026 上半期；日文站路徑以結束年命名）"
RES_H127E = "Capcom 決算短信英文版 FY3/2027 上半期（Consolidated Financial Results for the Six Months Ended September 30, 2026；第 1、8、11 頁，2026-12-23 讀原檔）"
RES_H127 = CP + "result/2026/2nd/result_2026_2nd_01.pdf（決算短信 FY3/2027 上半期；原檔本代理抓取失敗，數值為 2026-11-29 獨立核對者讀自該短信的回報，未由本代理重新開啟原檔）"
EXP_H127 = CP + "explanation/2026/2nd/explanation_2026_2nd_01.pdf（決算說明資料 FY3/2027 上半期，2026-10-27）"
GAM = "https://gaming.net/capcom-half-year-net-sales-rise-49-as-operating-profit-climbs（轉載 FY3/2027 上半期決算短信，2026-10-27；公司短信原檔 result_2026_2nd_01.pdf 抓取失敗）"
IR25A = CP + "annual/2025/annual_2025_finance_01.pdf（Integrated Report 2025 pp.75–80 十一年資料）"
IR25B = CP + "annual/2025/annual_2025_finance_02.pdf（Integrated Report 2025 分部與銷售本數歷年表）"
SA_IS = "https://stockanalysis.com/quote/tyo/9697/financials/"
SA_CF = "https://stockanalysis.com/quote/tyo/9697/financials/cash-flow-statement/"
SA_BS = "https://stockanalysis.com/quote/tyo/9697/financials/balance-sheet/?p=quarterly"
SA_ST = "https://stockanalysis.com/quote/tyo/9697/statistics/"
SA_Q = "https://stockanalysis.com/quote/tyo/9697/"
SA_FC = "https://stockanalysis.com/quote/tyo/9697/forecast/"
INV_H = "https://ng.investing.com/equities/capcom-co-ltd-historical-data"
INV_Q = "https://uk.investing.com/equities/capcom-co-ltd"
AI1 = "https://www.gamespark.jp/article/2026/03/23/164228.html（個人投資人說明會 Q&A 摘要，2026-03-23）"
AI2 = "https://www.gamebusiness.jp/article/2026/06/06/27139.html（FY3/2026 決算說明會 Q&A 摘要，2026-06-05 公布）"
MTO = CP + "annual/2025/annual_2025_mtol_01.pdf（Integrated Report 2025 中長期展望）"
RFP = "software_ai/data/batch2_market_params.json（JP：日本財務省 JGB 殖利率 CSV 10 年，2026-11-26）"
IV = "公司自揭 KPI／指引／管理層說法：有呈現成長與可達成的誘因"
IV_SV = "賣方預估／目標價：賣方有維持客戶關係與評等立場的誘因；資料商轉載"

F = []


def f(i, metric, val, unit, period, basis, src, tag, inc=""):
    F.append(dict(id=i, metric=metric, value=val, unit=unit, period=period, basis=basis, source=src, date=D, tag=tag, incentive=inc))


# ---- 合併損益（日本會計準則；3 月制，結束年標示）----
rev = {2022: (110054, IR25A), 2023: (125930, IR25A), 2024: (152410, IR25A), 2025: (169604, RES_FY26 + "；" + IR25A), 2026: (195365, RES_FY26)}
for fy, (v, s) in rev.items():
    f(f"rev.fy{fy}", "合併營收（net sales）", v, "百萬日圓", f"FY3/{fy}（{fy - 1}-04-01～{fy}-03-31）", "日本會計準則（J-GAAP）合併", s, "Verified")
cogs = {2022: (47042, SA_IS + "（營收減毛利；成本率 44.3% 與 " + IR25A + " 相符）"), 2023: (52110, SA_IS), 2024: (67755, SA_IS + "（成本率 44.5% 與 IR25 相符）"), 2025: (70846, RES_FY26), 2026: (85147, RES_FY26)}
for fy, (v, s) in cogs.items():
    f(f"cogs.fy{fy}", "營業成本（cost of sales）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", s, "Verified")
sga = {2025: (32980, RES_FY26), 2026: (34921, RES_FY26)}
for fy, (v, s) in sga.items():
    f(f"sga.fy{fy}", "銷管費（SG&A）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", s, "Verified")
oi = {2022: 42909, 2023: 50812, 2024: 57081, 2025: 65777, 2026: 75295}
for fy, v in oi.items():
    f(f"oi.fy{fy}", "營業利益", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併；財報口徑", IR25A if fy < 2026 else RES_FY26, "Verified")
ordp = {2025: 65635, 2026: 74134}
for fy, v in ordp.items():
    f(f"ord.fy{fy}", "經常利益（ordinary profit）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", RES_FY26, "Verified")
pti = {2024: (59292, SA_IS + "（資料商由稅前利益率回推，約略值；法定申報原文未讀）"), 2025: (65651, RES_FY26), 2026: (73934, RES_FY26), 2023: (51135, SA_IS + "（約略值）")}
for fy, (v, s) in pti.items():
    f(f"pti.fy{fy}", "稅前利益", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", s, "Verified" if fy >= 2025 else "Derived")
ni = {2022: 32553, 2023: 36737, 2024: 43374, 2025: 48453, 2026: 54587}
for fy, v in ni.items():
    f(f"ni.fy{fy}", "歸屬母公司淨利", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", IR25A if fy < 2026 else RES_FY26, "Verified")
for fy, v in ((2023, 87.36), (2024, 103.71), (2025, 115.85), (2026, 130.50)):
    f(f"eps.fy{fy}", "每股盈餘（基本；已按 2024-03-28 一拆二調整）", v, "日圓", f"FY3/{fy}", "J-GAAP；FY3/2023–FY3/2024 為資料商分割調整值（含稀釋 87.36／103.71）", (RES_FY26 if fy >= 2025 else SA_IS), "Verified")
f("tax.fy26", "所得稅合計（FY3/2026）", 19314, "百萬日圓", "FY3/2026", "J-GAAP", RES_FY26, "Verified")
f("tax.fy25", "所得稅合計（FY3/2025）", 17205, "百萬日圓", "FY3/2025", "J-GAAP", RES_FY26, "Verified")
f("nonop.int", "利息收入（FY3/2026）", 1547, "百萬日圓", "FY3/2026", "J-GAAP", RES_FY26, "Verified")
f("nonop.soc", "社會貢獻活動相關費用（營業外費用；FY3/2026；FY3/2025 為 1,663）", 3070, "百萬日圓", "FY3/2026", "J-GAAP", RES_FY26, "Verified")
for fy, v in ((2025, 40.0), (2026, 45.0)):
    f(f"dps.fy{fy}", "每股股利", v, "日圓", f"FY3/{fy}", "配息率 34.5%（FY3/2025、FY3/2026）", RES_FY26, "Verified")
f("dps.fy27f", "FY3/2027 股利預告（中間 23＋期末 23）", 46.0, "日圓", "FY3/2027 公司預告", "公司預告", RES_FY26 + "；" + GAM, "Interested-party", IV)
f("payout.fy26", "配息率（FY3/2026）", 0.345, "比率", "FY3/2026", "股利總額÷歸屬淨利", RES_FY26, "Verified")

# ---- 官方報告分部（Digital Contents／Arcade Operations／Amusement Equipments／Other）----
SEG = ["Digital Contents", "Arcade Operations", "Amusement Equipments", "Other"]
segs = {  # FY3/2022..2026 外部營收，百萬日圓（IR25 與決算短信）
    "Digital Contents": {2022: 87534, 2023: 98158, 2024: 119841, 2025: 125128, 2026: 144277},
    "Arcade Operations": {2022: 12404, 2023: 15609, 2024: 19343, 2025: 22750, 2026: 25656},
    "Amusement Equipments": {2022: 5749, 2023: 7801, 2024: 9020, 2025: 15613, 2026: 17780},
    "Other": {2022: 4366, 2023: 4360, 2024: 4204, 2025: 6111, 2026: 7650}}
for z in SEG:
    for fy, v in segs[z].items():
        f(f"seg.{z}.fy{fy}", f"{z} 營收", v, "百萬日圓", f"FY3/{fy}", "報告分部營收（含其他）；分部合計與合併差 1–2 百萬日圓＝公司揭露值四捨五入",
          (RES_FY26 if fy >= 2025 else IR25B), "Verified")
segoi = {"Digital Contents": {2025: 65172, 2026: 70618}, "Arcade Operations": {2025: 2432, 2026: 3201},
         "Amusement Equipments": {2025: 6701, 2026: 10033}, "Other": {2025: 2484, 2026: 3645}}
for z in SEG:
    for fy, v in segoi[z].items():
        f(f"segoi.{z}.fy{fy}", f"{z} 分部利益", v, "百萬日圓", f"FY3/{fy}", "報告分部利益", RES_FY26, "Verified")
f("segoi.adj.fy26", "調整額（未分攤公司費用；FY3/2026；FY3/2025 為 −11,013）", -12203, "百萬日圓", "FY3/2026", "J-GAAP", RES_FY26, "Verified")
# 季（日本會計季）：FY3/2026 Q3＝9M−H1、Q4＝FY−9M；FY3/2027 Q1、Q2＝H1−Q1
h126 = {"Digital Contents": 49852, "Arcade Operations": 12450, "Amusement Equipments": 15191, "Other": 3657}
m926 = {"Digital Contents": 73411, "Arcade Operations": 18581, "Amusement Equipments": 17766, "Other": 5556}
q127 = {"Digital Contents": 54648, "Arcade Operations": 6762, "Amusement Equipments": 7097, "Other": 1902}
h127 = {"Digital Contents": 85141, "Arcade Operations": 15709, "Amusement Equipments": 16549, "Other": 3486}
for z in SEG:
    f(f"seg.{z}.h126", f"{z} 營收", h126[z], "百萬日圓", "FY3/2026 上半期（2025-04～09）", "報告分部", RES_H126, "Verified")
    f(f"seg.{z}.9m26", f"{z} 營收", m926[z], "百萬日圓", "FY3/2026 前三季累計（2025-04～12）", "報告分部", RES_9M26, "Verified")
    f(f"seg.{z}.q127", f"{z} 營收", q127[z], "百萬日圓", "FY3/2027 第 1 季（2026-04～06）", "報告分部", RES_Q1, "Verified")
    f(f"seg.{z}.h127", f"{z} 營收", h127[z], "百萬日圓", "FY3/2027 上半期（2026-04～09）", "報告分部", GAM + "；" + EXP_H127 + "（100 百萬日圓位互核一致）", "Verified")
for k, v, per, s in (("rev.h126", 81152, "FY3/2026 上半期", RES_H126), ("rev.9m26", 115315, "FY3/2026 前三季累計", RES_9M26), ("rev.q127", 70410, "FY3/2027 第 1 季", RES_Q1),
                     ("rev.h127", 120887, "FY3/2027 上半期", GAM), ("oi.h126", 39333, "FY3/2026 上半期", RES_H126), ("oi.9m26", 54302, "FY3/2026 前三季累計", RES_9M26),
                     ("oi.q127", 41054, "FY3/2027 第 1 季", RES_Q1), ("oi.h127", 60769, "FY3/2027 上半期", GAM), ("ni.h127", 43083, "FY3/2027 上半期歸屬淨利", GAM),
                     ("ni.h126", 27514, "FY3/2026 上半期歸屬淨利", RES_H126), ("ord.h127", 61212, "FY3/2027 上半期經常利益", GAM)):
    f(k, per + " " + ("營收" if k.startswith("rev") else "利益"), v, "百萬日圓", per, "J-GAAP 合併", s, "Verified")
for z, v in (("Digital Contents", 52308), ("Arcade Operations", 2681), ("Amusement Equipments", 9275), ("Other", 1975)):
    f(f"segoi.{z}.h127", f"{z} 分部利益", v, "百萬日圓", "FY3/2027 上半期", "報告分部利益", GAM, "Verified")
for z, v in (("Digital Contents", 37597), ("Arcade Operations", 899), ("Amusement Equipments", 4045), ("Other", 1266)):
    f(f"segoi.{z}.q127", f"{z} 分部利益", v, "百萬日圓", "FY3/2027 第 1 季", "報告分部利益", RES_Q1, "Verified")
for z, v in (("Digital Contents", 31378), ("Arcade Operations", 2019), ("Amusement Equipments", 9078), ("Other", 2080)):
    f(f"segoi.{z}.h126", f"{z} 分部利益", v, "百萬日圓", "FY3/2026 上半期", "報告分部利益", RES_H126, "Verified")
for z, v in (("Digital Contents", 46067), ("Arcade Operations", 2681), ("Amusement Equipments", 10545), ("Other", 2943)):
    f(f"segoi.{z}.9m26", f"{z} 分部利益", v, "百萬日圓", "FY3/2026 前三季累計", "報告分部利益", RES_9M26, "Verified")

# ---- 命題指標：銷售本數（Digital Contents，萬本）、數位比率、營收拆解（億日圓）----
units = {2022: (3260, 860, 2400, 2460, 800), 2023: (4170, 1240, 2930, 3730, 440), 2024: (4589, 959, 3629, 4135, 454), 2025: (5187, 1238, 3949, 4672, 514), 2026: (5907, 960, 4946, 5493, 413)}
for fy, (tot, new, cat, dig, phy) in units.items():
    for k, nm, v in (("tot", "銷售本數合計", tot), ("new", "新作銷售本數", new), ("cat", "舊作目錄銷售本數", cat), ("dig", "數位銷售本數", dig), ("phy", "實體銷售本數", phy)):
        f(f"u.{k}.fy{fy}", nm, v / 100.0, "百萬本", f"FY3/{fy}", "Digital Contents 銷售本數（新作＝當年度發售之作品；舊作＝先前年度發售）", EXP_FY26 + "（億日圓、萬本單位；公司 5 年表）", "Verified")
f("u.ovs.fy26", "海外銷售本數占比（FY3/2026）", 0.899, "比率", "FY3/2026", "海外 5,313 萬本 ÷ 合計 5,907 萬本", EXP_FY26, "Verified")
f("u.dig.fy26", "數位銷售本數占比（FY3/2026）", 0.930, "比率", "FY3/2026", "數位 5,493 萬 ÷ 5,907 萬", EXP_FY26, "Verified")
for k, nm, v, per in (("tot", "銷售本數合計", 36.86, "FY3/2027 上半期"), ("new", "新作", 4.68, "FY3/2027 上半期"), ("cat", "舊作目錄", 32.18, "FY3/2027 上半期"),
                      ("dig", "數位", 34.05, "FY3/2027 上半期"), ("phy", "實體", 2.81, "FY3/2027 上半期")):
    f(f"u.{k}.h127", nm + "銷售本數", v, "百萬本", per, "Digital Contents", EXP_H127 + "；" + GAM, "Verified")
for k, v in (("tot", 23.84), ("new", 0.99), ("cat", 22.85)):
    f(f"u.{k}.h126", "銷售本數 " + k, v, "百萬本", "FY3/2026 上半期", "Digital Contents", EXP_H127, "Verified")
for fy, (tot, new) in {2023: (21.30, 5.25), 2024: (22.60, 5.00), 2025: (20.02, 1.07)}.items():
    f(f"u.tot.h1.fy{fy}", "上半期銷售本數合計", tot, "百萬本", f"FY3/{fy} 上半期", "Digital Contents", EXP_H127 + "（5 期上半期表；欄序由摘要器重組，合計與 5 年表相符）", "Verified")
    f(f"u.new.h1.fy{fy}", "上半期新作銷售本數", new, "百萬本", f"FY3/{fy} 上半期", "Digital Contents", EXP_H127, "Verified")
f("u.plan27", "FY3/2027 公司計畫：合計 6,500 萬、新作 1,200 萬、目錄 5,300 萬、數位 6,200 萬、實體 300 萬本", 6500, "萬本", "FY3/2027 計畫", "公司計畫（Interested-party；不作基準）", EXP_FY26, "Interested-party", IV)
dc = {  # 億日圓：套裝、數位（含授權）、手遊
    2022: (300, 533, 42), 2023: (180, 773, 28), 2024: (193, 969, 35), 2025: (180, 1036, 34), 2026: (162, 1256, 23)}
for fy, (pk, dg, mb) in dc.items():
    f(f"dc.pkg.fy{fy}", "Digital Contents 套裝（實體）銷售額", pk / 10.0, "十億日圓", f"FY3/{fy}", "Digital Contents；公司以億日圓揭露", EXP_FY26 + "；" + IR25B, "Verified")
    f(f"dc.dig.fy{fy}", "Digital Contents 數位銷售額（含數位授權）", dg / 10.0, "十億日圓", f"FY3/{fy}", "Digital Contents；公司以億日圓揭露", EXP_FY26 + "；" + IR25B, "Verified")
    f(f"dc.mob.fy{fy}", "Digital Contents 手遊內容", mb / 10.0, "十億日圓", f"FY3/{fy}", "Digital Contents；公司以億日圓揭露", EXP_FY26 + "；" + IR25B, "Verified")
for fy, v in ((2025, -19.8), (2026, 12.3)):
    f(f"dc.defr.fy{fy}", "Digital Contents 遞延收益影響額（當年度認列＋／遞延−）", v, "十億日圓", f"FY3/{fy}", "公司以億日圓揭露；FY3/2025 為 −198、FY3/2026 為 +123（億日圓）", EXP_FY26, "Verified")
for k, nm, v in (("pkg", "套裝", 12.3), ("dig", "數位（含授權）", 71.5), ("mob", "手遊", 1.2), ("defr", "遞延收益影響額（H1）", 7.5)):
    f(f"dc.{k}.h127", "Digital Contents 上半期 " + nm, v, "十億日圓", "FY3/2027 上半期", "公司以億日圓揭露", EXP_H127, "Verified")
for k, nm, v in (("pkg", "套裝", 5.2), ("dig", "數位（含授權）", 43.5), ("mob", "手遊", 1.0), ("defr", "遞延收益影響額（H1）", 14.1)):
    f(f"dc.{k}.h126", "Digital Contents 上半期 " + nm, v, "十億日圓", "FY3/2026 上半期", "公司以億日圓揭露", EXP_H127, "Verified")
# 開發投資、人力
for fy, v, s in ((2022, 29.862, IR25A), (2023, 37.719, IR25A), (2024, 43.042, IR25A), (2025, 48.9, EXP_FY26 + "（IR25 為 49.496；兩份公司文件口徑差 1.2%，本模型用決算說明資料口徑，與 FY3/2026 同源）"), (2026, 54.8, EXP_FY26)):
    f(f"rd.fy{fy}", "開發投資額（R&D investment）", v, "十億日圓", f"FY3/{fy}", "公司定義之開發投資額（含資本化於遊戲軟體仕掛品之部分與直接費用化部分）", s, "Verified")
f("rd.h127", "開發投資額 上半期", 27.3, "十億日圓", "FY3/2027 上半期", "公司定義", EXP_H127, "Verified")
f("rd.h126", "開發投資額 上半期", 23.7, "十億日圓", "FY3/2026 上半期", "公司定義", EXP_H127, "Verified")
f("rd.plan27", "開發投資額 FY3/2027 公司計畫", 62.9, "十億日圓", "FY3/2027 計畫", "公司計畫（Interested-party；不作基準）", EXP_FY26, "Interested-party", IV)
for fy, v, s in ((2021, 24.443, IR25A), (2022, 31.192, IR25A), (2023, 38.510, IR25A), (2024, 39.035, IR25A), (2025, 49.209, RES_FY26), (2026, 54.628, RES_FY26)):
    f(f"wip.fy{fy}", "遊戲軟體仕掛品（work in progress for game software；期末）", v, "十億日圓", f"FY3/{fy} 期末", "資產負債表", s, "Verified")
f("wip.q127", "遊戲軟體仕掛品（2026-06-30）", 56.510, "十億日圓", "2026-06-30", "資產負債表", RES_Q1, "Verified")
f("wip.h127", "遊戲軟體仕掛品（2026-09-30；100 百萬日圓位）", 60.7, "十億日圓", "2026-09-30", "資產負債表", EXP_H127, "Verified")
for fy, v, s in ((2025, 2846, EXP_FY26), (2026, 3011, EXP_FY26)):
    f(f"dev.fy{fy}", "連結開發人員數", v, "人", f"FY3/{fy} 期末", "公司定義之連結開發人員", s, "Verified")
f("dev.h127", "連結開發人員數（2026-09-30）", 3149, "人", "FY3/2027 上半期末", "公司定義", EXP_H127, "Verified")
f("dev.plan27", "連結開發人員數 FY3/2027 公司計畫", 3180, "人", "FY3/2027 計畫", "公司計畫（Interested-party）", EXP_H127, "Interested-party", IV)
for fy, v in ((2025, 3766), (2026, 3976)):
    f(f"emp.fy{fy}", "連結員工數", v, "人", f"FY3/{fy} 期末", "公司定義", EXP_FY26, "Verified")
f("emp.h127", "連結員工數（2026-09-30）", 4156, "人", "FY3/2027 上半期末", "公司定義", EXP_H127, "Verified")
for fy, v in ((2022, 3.388), (2023, 3.438), (2024, 4.221), (2025, 4.675), (2026, 5.200)):
    f(f"da.fy{fy}", "折舊攤銷（現金流量表）", v, "十億日圓", f"FY3/{fy}", "J-GAAP", SA_CF + "；" + RES_FY26, "Verified")
for fy, v, s in ((2023, 9.624, IR25A), (2024, 6.654, IR25A), (2025, 8.313, IR25A + "（決算說明資料為 8.3）"), (2026, 17.7, EXP_FY26)):
    f(f"capex.fy{fy}", "資本支出（capital expenditures；公司定義）", v, "十億日圓", f"FY3/{fy}", "公司定義（含無形資產）", s, "Verified")
for fy, v, s in ((2023, 5.293, IR25A), (2024, 7.393, IR25A), (2025, 10.2, EXP_FY26), (2026, 9.4, EXP_FY26)):
    f(f"promo.fy{fy}", "宣傳費（promotional expenses）", v, "十億日圓", f"FY3/{fy}", "公司定義", s, "Verified")
for fy, v in ((2023, -22.179), (2024, -6.070), (2025, 5.870), (2026, -25.748)):
    f(f"wc.fy{fy}", "營運資金變動（現金流量表；資料商彙總）", v, "十億日圓", f"FY3/{fy}", "資料商彙總，負＝現金流出", SA_CF, "Verified")
for fy, v in ((2023, 21.789), (2024, 36.921), (2025, 67.618), (2026, 31.380)):
    f(f"cfo.fy{fy}", "營業現金流", v, "十億日圓", f"FY3/{fy}", "J-GAAP", RES_FY26 + "；" + IR25A, "Verified")
f("fx.h127", "USD/JPY 平均匯率（FY3/2027 上半期）", 157, "日圓/US$", "FY3/2027 上半期", "公司揭露的期間平均", EXP_H127, "Verified")
f("fx.h126", "USD/JPY 平均匯率（FY3/2026 上半期）", 148, "日圓/US$", "FY3/2026 上半期", "公司揭露的期間平均", EXP_H127, "Verified")
f("fx.plan27", "USD/JPY 公司計畫假設（FY3/2027）", 140, "日圓/US$", "FY3/2027", "公司計畫假設（Interested-party）", EXP_H127, "Interested-party", IV)
# 其他分部
f("arc.st.h127", "街機店舖數（2026-09-30）", 63, "店", "FY3/2027 上半期末", "Arcade Operations", EXP_H127 + "；" + GAM, "Verified")
f("arc.st.h126", "街機店舖數（2025-09-30）", 57, "店", "FY3/2026 上半期末", "Arcade Operations", EXP_H127, "Verified")
f("arc.st.plan27", "街機店舖數 FY3/2027 計畫", 70, "店", "FY3/2027 計畫", "公司計畫（Interested-party）", EXP_H127, "Interested-party", IV)
f("arc.same.h127", "街機同店營收指數（H1 FY3/2027 對前一年）", 1.20, "比率", "FY3/2027 上半期", "Arcade Operations", EXP_H127, "Interested-party", IV)
f("ae.units.h127", "新作柏青嫂（pachislo）販售台數（FY3/2027 上半期）", 41000, "台", "FY3/2027 上半期", "Amusement Equipments；公司計畫全年 5.3 萬台", EXP_H127, "Verified")
# ---- 資產負債 ----
bs = {"cash.fy26": (148.002, "現金及存款（2026-03-31）", RES_FY26), "cash.fy25": (166.783, "現金及存款（2025-03-31）", RES_FY26), "cash.q127": (161.208, "現金及存款（2026-06-30）", RES_Q1),
      "cash.h127": (151.634, "現金及存款（2026-09-30；決算短信，百萬日圓位；決算說明資料 100 百萬日圓位為 151.6，互核一致）", RES_H127), "sec.fy26": (15.053, "投資有價證券（2026-03-31；FY3/2025 為 0.015）", RES_FY26),
      "lease.fy26": (5.097, "租賃負債（流動 1.544＋非流動 3.553；2026-03-31）", RES_FY26), "debt.fy26": (0.0, "借款（2026-03-31；FY3/2025 為 6.591）", RES_FY26),
      "debt.h127": (0.0, "借款（2026-09-30；資料商彙總總債務為零）", SA_BS), "mi.fy26": (0.014, "非控制權益（2026-03-31）", RES_FY26), "mi.h127": (0.010, "非控制權益（2026-09-30；百萬日圓位為 10）", RES_H127E),
      "sec.buy.h127": (14.527, "投資有價證券購入（FY3/2027 上半期現金流量表）", RES_H127E),
      "ta.h127": (365.399, "總資產（2026-09-30）", GAM), "na.h127": (299.456, "淨資產（2026-09-30）", GAM), "defrev.fy26": (9.065, "遞延收益（流動；2026-03-31；FY3/2025 為 20.590）", RES_FY26)}
for k, (v, nm, s) in bs.items():
    f(k, nm, v, "十億日圓", "FY3/2027 上半期" if k == "sec.buy.h127" else "期末", "J-GAAP 現金流量表" if k == "sec.buy.h127" else "J-GAAP 資產負債表", s, "Verified")
f("sh.iss", "發行股數（2026-09-30；與 2026-03-31 相同）", 533.011246, "百萬股", "2026-09-30", "含庫藏股", RES_H127, "Verified")
f("sh.trs", "庫藏股數（2026-09-30；含員工持股信託持有；百萬股位）", 114.670, "百萬股", "2026-09-30", "含 ESOP 信託", RES_H127, "Verified")
f("sh.out", "流通股數（發行減庫藏；2026-09-30＝評價日；533.011−114.670）", 418.342, "百萬股", "2026-09-30", "決算短信期末發行股數減庫藏股數", RES_H127 + "；2026-06-30 為 418.321（" + RES_Q1 + "），統計頁 418.32 百萬（" + SA_ST + "）", "Verified")
f("sh.out.q1", "流通股數（2026-06-30；前版評價股數，保留對照）", 418.320551, "百萬股", "2026-06-30", "發行 533,011,246 − 庫藏 114,690,695", RES_Q1, "Verified")
f("sh.avg.fy26", "FY3/2026 加權平均股數", 418.289636, "百萬股", "FY3/2026", "決算短信", RES_FY26, "Verified")
f("sh.dil", "稀釋影響：FY3/2026 稀釋後 EPS 130.47 對基本 130.50（−0.02%）；員工股份給付權利（share award rights）0.388 十億日圓", 0.0002, "比率", "FY3/2026", "決算短信", RES_FY26, "Verified")
f("split", "股票分割：2024-03-28 一拆二（發行股數 266.5 百萬→533.0 百萬）；其後至 2026-11-29 未見新分割", "2-for-1", "文字", "2024-03-28", "資料商統計頁「last split」；發行股數 533,011,246 自 FY3/2025 起不變", SA_ST, "Verified")
f("split.pre", "2024-03-28 以前的分割（2018 年前後）：未查", "未查", "文字", "—", "—", "—", "Assumed")
# ---- 價格、貝它、共識 ----
f("px", "收盤價（2026-11-27）", 4321, "日圓", "2026-11-27", "東證收盤", INV_H + "（第二來源：2026-11-20 收盤 4,424 與 " + SA_Q + " 一致）", "Verified")
f("px.1120", "收盤價（2026-11-20）", 4424, "日圓", "2026-11-20", "東證收盤", SA_Q + "；" + INV_H, "Verified")
f("beta.sa", "Beta（5 年；資料商）", 0.49, "—", "2026-10-24", "5Y monthly", SA_ST + "（主頁 2026-11-20 為 0.48）", "Verified")
f("beta.inv", "Beta（investing.com；第二來源）", 0.46, "—", "2026-10", "資料商", INV_Q, "Verified")
f("rf", "無風險利率：日本 10 年期公債（2026-11-26）", 0.02704, "比率", "2026-11-26", "日本財務省 JGB 10 年", RFP, "Verified")
f("cons.tp", "賣方平均目標價（18 家；2026-11-20；S&P Global 經 stockanalysis）", 4816.11, "日圓", "2026-11-20", "平均；2026-10-02 頁面為 4,608（中位 4,600、低 3,660、高 5,300）", SA_Q + "；" + SA_FC, "Interested-party", IV_SV)
f("cons.rev27", "賣方營收共識 FY3/2027（18 家；2026-10-02，H1 決算前）", 222.05, "十億日圓", "FY3/2027", "平均；範圍 208.8–236.0", SA_FC, "Interested-party", IV_SV)
f("cons.rev28", "賣方營收共識 FY3/2028（2026-10-02，H1 決算前）", 244.44, "十億日圓", "FY3/2028", "平均；細項需付費而未取得", SA_FC, "Interested-party", IV_SV)
f("cons.eps", "賣方 EPS 共識 FY3/2027、FY3/2028", "未找到", "文字", "—", "頁面顯示 n/a", SA_FC, "Assumed")
f("guid.rev27", "公司 FY3/2027 指引：營收 210,000、營業利益 83,000、經常利益 83,000、歸屬淨利 58,000（2026-05-13 公布；2026-10-27 維持）", 210000, "百萬日圓", "FY3/2027", "公司指引（Interested-party；只作參照，不作基準）", EXP_FY26 + "；" + GAM, "Interested-party", IV)
f("guid.oi27", "公司 FY3/2027 營業利益指引", 83000, "百萬日圓", "FY3/2027", "公司指引", RES_FY26, "Interested-party", IV)
f("guid.ni27", "公司 FY3/2027 歸屬淨利指引", 58000, "百萬日圓", "FY3/2027", "公司指引", RES_FY26, "Interested-party", IV)
f("guid.init26", "公司 FY3/2026 初始指引：營收 190,000、營業利益 73,000；實績 195,365、75,295（高於初始指引 2.8%／3.1%）", 190000, "百萬日圓", "FY3/2026", "公司指引（Interested-party）對照實績", GAM + "；" + RES_FY26 + "；investgame 轉載 H1 FY3/2026 說明資料", "Interested-party", IV)
f("goal.100m", "公司長期目標：年銷售本數 1 億本、營業利益年增率 10% 以上（無達成年度）", 100, "百萬本", "長期", "公司目標（Interested-party）", MTO, "Interested-party", IV)
# ---- AI 相關揭露 ----
for i, m, b, s in (
    ("ai.policy", "不把生成式 AI 產出的素材實裝於遊戲內容；積極用於提升開發效率與生產力（圖像、音效、程式測試中）；2025-01 已揭露用於發想", "未量化（無成本、人數、效率數字）", AI1),
    ("ai.scope", "生成式 AI 限於定型業務：資訊蒐集、參考資料、使用者分析、互動手冊、錯誤檢查、會議記錄；創造力由人負責；已部分實際運用，效率數字『需時間才能量化』", "未量化", AI2),
    ("ai.outlook", "中長期展望：遊戲事業『可能因 AI 等新技術而進一步改變』，持續探索與技術驗證；無 AI 預算或時程；開發設施 2027 年完工（大阪總部旁）", "未量化", MTO),
    ("ai.units", "AI 營收、AI 專案成本、AI 推論成本、因 AI 減少之人數：未找到（公司未揭露）", "未找到", "—")):
    f(i, m, b, "文字", "2025-01～2026-06", "公司揭露／管理層說法", s, "Interested-party" if s != "—" else "Assumed", IV if s != "—" else "")
f("pacing", "Pragmata 發售 FY3/2027 上半期累計 273 萬本；Onimusha: Way of the Sword 178 萬本；Resident Evil Requiem 累計 851 萬本；MH World 3,083 萬本、RE2 2,038 萬、RE7 1,887 萬、RE4 1,715 萬、RE Village 1,627 萬、DMC5 1,478 萬、RE3 1,493 萬（至 2026-09-30）", 2.73, "百萬本", "至 2026-09-30", "公司 Platinum Titles 與說明資料（IR『Platinum Titles』頁本身未能抓取）", EXP_H127, "Verified")

# ---- 同業 Beta（資料商 5 年；日期為頁面日）----
for tk, nm, v, dt, url in (("nintendo", "任天堂", 0.21, "2026-10-23", "https://stockanalysis.com/quote/tyo/7974/"), ("konami", "Konami", 0.38, "2026-11-27", "https://stockanalysis.com/quote/tyo/9766/"),
                           ("squareenix", "Square Enix", 0.33, "2026-10-21", "https://stockanalysis.com/quote/tyo/9684/"), ("bandainamco", "Bandai Namco", 0.11, "2026-09-11", "https://stockanalysis.com/quote/tyo/7832/"),
                           ("koeitecmo", "Koei Tecmo", 0.28, "2026-08-31", "https://stockanalysis.com/quote/tyo/3635/"), ("nexon", "Nexon", 0.57, "2026-10-02", "https://stockanalysis.com/quote/tyo/3659/"),
                           ("ttwo", "Take-Two", 0.92, "2026-11-20", "https://stockanalysis.com/stocks/ttwo/")):
    f(f"peer.beta.{tk}", f"{nm} Beta（5 年）", v, "—", dt, "資料商 5Y monthly", url + "（WebFetch；頁面日 " + dt + "）", "Verified")


def main():
    with open(os.path.join(HERE, "data", "facts_capcom.csv"), "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        for x in F:
            v = json.dumps(x["value"], ensure_ascii=False) if isinstance(x["value"], dict) else x["value"]
            w.writerow([x["metric"], v, x["unit"], x["period"], x["basis"], x["source"], x["date"], x["tag"], x["incentive"]])
    json.dump(F, open(os.path.join(HERE, "data", "facts_capcom.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    bad = [x["id"] for x in F if x["tag"] not in ("Verified", "Interested-party", "Analogy", "Assumed", "Derived") or (x["tag"] == "Interested-party" and not x["incentive"])]
    ids = [x["id"] for x in F]
    dup = {i for i in ids if ids.count(i) > 1}
    assert not bad and not dup, (bad, dup)
    val = {x["id"]: x["value"] for x in F}
    for fy in (2022, 2023, 2024, 2025, 2026):
        s = sum(val[f"seg.{z}.fy{fy}"] for z in SEG); t = val[f"rev.fy{fy}"]
        print(f"FY3/{fy} 分部合計 {s} − 合併 {t} = {s - t}")
    for tag, per in (("h126", "rev.h126"), ("9m26", "rev.9m26"), ("q127", "rev.q127"), ("h127", "rev.h127")):
        s = sum(val[f"seg.{z}.{tag}"] for z in SEG); print(f"{tag} 分部合計 {s} − 合併 {val[per]} = {s - val[per]}")
    print(f"事實 {len(F)} 筆")


if __name__ == "__main__":
    main()
