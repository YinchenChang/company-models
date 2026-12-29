#!/usr/bin/env python3
"""任天堂（東證 7974）事實總帳：產生 data/facts_nintendo.csv 與 data/facts_nintendo.json（建置腳本讀 json）。
每列：id、指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
金額單位：百萬日圓（除非另註；「十億日圓」者為決算說明資料或換算值）。會計年度 3 月制：本檔以「結束年」標示，FY3/2026＝2025-04-01～2026-03-31
（任天堂自己也稱 FY26＝FY3/2026；與 Capcom 英文站「FY2025」的命名不同，本模型一律寫 FY3/2026 或 FY2026＝結束年）。擷取日 2026-12-07。
重要限制：全部數字經 WebFetch 摘要模型轉錄，PDF 原文未逐字人工核對；shell 對任天堂網站的直接下載被 proxy 擋下（403），無法以 pdftotext 讀原文。
摘要器曾把決算說明資料中「硬體占比」與「第一方軟體占比」兩個百分比對調（250508_5e 的抽取），本檔以 260508_5e 與 240507_4e／230509_4e 的標示互核後採用（見各列口徑）。
用法：python3 software_ai/nintendo/facts_nintendo.py
"""
import csv, json, os

HERE = os.path.dirname(os.path.abspath(__file__))
D = "2026-12-07"
P = "https://www.nintendo.co.jp/ir/pdf/"
TS_H127 = P + "2026/261105e.pdf（決算短信 FY3/2027 上半期，2026-11-05）"
SM_H127 = P + "2026/261105_3e.pdf（決算說明資料 FY3/2027 上半期，2026-11-05）"
QA_H127 = P + "2026/261106_2e.pdf（2026-11-06 簡報會問答摘要）"
BRF_H127 = P + "2026/261106e.pdf（2026-11-06 簡報會）"
SM_Q1 = P + "2026/260806_2e.pdf（決算說明資料 FY3/2027 第 1 季，2026-08-06）"
TS_FY26 = P + "2026/260508e.pdf（決算短信 FY3/2026，2026-05-08）"
SM_FY26 = P + "2026/260508_5e.pdf（決算說明資料 FY3/2026，2026-05-08；260508_4e.pdf 為同名文件）"
DIV_FY26 = P + "2026/260508_2e.pdf（配息公告 2026-05-08）"
AR26 = P + "2026/annual2603e.pdf（Annual Report 2026，截至 p.34 的可見文字；p.3 五年財務摘要）"
SM_FY25 = P + "2025/250508_5e.pdf（決算說明資料 FY3/2025，2025-05-08）"
SM_FY24 = P + "2024/240507_4e.pdf（決算說明資料 FY3/2024，2024-05-07）"
SM_FY23 = P + "2023/230509_4e.pdf（決算說明資料 FY3/2023，2023-05-09）"
TS_FY24 = "https://ohp.nintendo.co.jp/ir/pdf/2024/240507e.pdf（決算短信 FY3/2024，2024-05-07）"
TS_FY23 = P + "2023/230509e.pdf（決算短信 FY3/2023，2023-05-09）"
HS = "https://www.nintendo.co.jp/ir/en/finance/hard_soft/index.html（Dedicated Video Game Sales Units，累計至 2026-09-30）"
SA_ST = "https://stockanalysis.com/quote/tyo/7974/statistics/（頁面 Last updated 2026-10-19；快取讀取）"
SA_FC = "https://stockanalysis.com/quote/tyo/7974/forecast/（頁面 Last updated 2026-09-26；快取讀取 2026-10-25）"
GR = "https://www.gamesradar.com/uk/platforms/nintendo/nintendo-says-it-doesnt-need-generative-ai-to-make-games-because-it-has-decades-of-know-how-and-doesnt-want-any-issues-with-intellectual-property-rights/（2024-07-03 文章，轉述同週股東問答）"
CAPF = "software_ai/capcom/data/facts_capcom.csv（該檔 2026-11-29 讀自 stockanalysis 各公司頁；本代理未重取）"
IV = "公司自揭 KPI／指引／管理層說法：有呈現成長與可達成的誘因"
IV_SV = "賣方預估／目標價：賣方有維持客戶關係與評等立場的誘因；資料商轉載"

F = []


def f(i, metric, val, unit, period, basis, src, tag, inc=""):
    F.append(dict(id=i, metric=metric, value=val, unit=unit, period=period, basis=basis, source=src, date=D, tag=tag, incentive=inc))


# ---- 合併損益（日本會計準則；3 月制，結束年標示）----
rev = {2022: (1695344, AR26 + "；" + TS_FY23), 2023: (1601677, AR26 + "；" + TS_FY24), 2024: (1671865, AR26 + "；" + TS_FY24), 2025: (1164922, AR26 + "；" + TS_FY26), 2026: (2313051, AR26 + "；" + TS_FY26)}
for fy, (v, s) in rev.items():
    f(f"rev.fy{fy}", "合併營收（net sales）", v, "百萬日圓", f"FY3/{fy}（{fy - 1}-04-01～{fy}-03-31）", "日本會計準則（J-GAAP）合併", s, "Verified")
cogs = {2022: (749299, TS_FY23), 2023: (716237, TS_FY24 + "；" + TS_FY23), 2024: (717530, TS_FY24), 2025: (454754, TS_FY26), 2026: (1404094, TS_FY26)}
for fy, (v, s) in cogs.items():
    f(f"cogs.fy{fy}", "營業成本（cost of sales）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", s, "Verified")
sga = {2022: (353283, TS_FY23), 2023: (381065, TS_FY24 + "；" + TS_FY23), 2024: (425393, TS_FY24), 2025: (427614, TS_FY26 + "（SG&A 列標籤由摘要器依列表推定；與毛利減營業利益相符）"), 2026: (548839, TS_FY26 + "（同上）")}
for fy, (v, s) in sga.items():
    f(f"sga.fy{fy}", "銷管費（SG&A）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", s, "Verified")
oi = {2022: (592760, AR26 + "；" + TS_FY23), 2023: (504375, AR26 + "；" + TS_FY24), 2024: (528941, AR26 + "；" + TS_FY24), 2025: (282553, AR26 + "；" + TS_FY26), 2026: (360117, AR26 + "；" + TS_FY26)}
for fy, (v, s) in oi.items():
    f(f"oi.fy{fy}", "營業利益", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併；財報口徑", s, "Verified")
ordp = {2022: (670813, TS_FY23), 2023: (601070, TS_FY24 + "；" + TS_FY23), 2024: (680497, TS_FY24), 2025: (372316, TS_FY26), 2026: (542196, TS_FY26)}
for fy, (v, s) in ordp.items():
    f(f"ord.fy{fy}", "經常利益（ordinary profit）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", s, "Verified")
pti = {2022: (674389, TS_FY23), 2023: (600757, TS_FY24 + "；" + TS_FY23), 2024: (680722, TS_FY24), 2025: (372331, TS_FY26), 2026: (568194, TS_FY26)}
for fy, (v, s) in pti.items():
    f(f"pti.fy{fy}", "稅前利益", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", s, "Verified")
ni = {2022: (477691, AR26 + "；" + TS_FY23), 2023: (432768, AR26 + "；" + TS_FY24), 2024: (490602, AR26 + "；" + TS_FY24), 2025: (278806, AR26 + "；" + TS_FY26), 2026: (424056, AR26 + "；" + TS_FY26)}
for fy, (v, s) in ni.items():
    f(f"ni.fy{fy}", "歸屬母公司淨利", v, "百萬日圓", f"FY3/{fy}", "J-GAAP 合併", s, "Verified")
for fy, v, s in ((2022, 404.67, TS_FY23 + "（2022-10-01 一拆十後口徑，公司已重編）"), (2023, 371.41, TS_FY24 + "；" + TS_FY23), (2024, 421.39, TS_FY24), (2025, 239.47, TS_FY26), (2026, 364.51, TS_FY26)):
    f(f"eps.fy{fy}", "每股盈餘（基本；已按 2022-10-01 一拆十調整）", v, "日圓", f"FY3/{fy}", "J-GAAP", s, "Verified")
for fy, v, s in ((2022, 3317, TS_FY23), (2023, 25499, TS_FY24), (2024, 51412, TS_FY24), (2025, 56176, TS_FY26), (2026, 46062, TS_FY26)):
    f(f"intinc.fy{fy}", "利息收入（營業外）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP", s, "Verified")
for fy, v, s in ((2022, 26672, TS_FY23), (2023, 26599, TS_FY24), (2024, 30099, TS_FY24), (2025, 35125, TS_FY26), (2026, 82792, TS_FY26 + "；" + AR26 + "（營業外收益主因為對 The Pokémon Company 的權益法投資收益）")):
    f(f"eqinc.fy{fy}", "權益法投資收益（營業外）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP", s, "Verified")
for fy, v, s in ((2022, 45626, TS_FY23), (2023, 39720, TS_FY24), (2024, 61589, TS_FY24), (2025, -7913, TS_FY26), (2026, 44339, TS_FY26)):
    f(f"fxgain.fy{fy}", "匯兌損益（營業外；正＝利益）", v, "百萬日圓", f"FY3/{fy}", "J-GAAP", s, "Verified")
f("tax.fy26", "所得稅合計（FY3/2026）", 144101, "百萬日圓", "FY3/2026", "J-GAAP；稅前 568,194", TS_FY26, "Verified")
f("tax.fy25", "所得稅合計（FY3/2025）", 93478, "百萬日圓", "FY3/2025", "J-GAAP；稅前 372,331", TS_FY26, "Verified")
f("tax.fy24", "所得稅合計（FY3/2024）", 190080, "百萬日圓", "FY3/2024", "J-GAAP；稅前 680,722", TS_FY24, "Verified")
f("tax.fy23", "所得稅合計（FY3/2023）", 167957, "百萬日圓", "FY3/2023", "J-GAAP；稅前 600,757", TS_FY24, "Verified")
for fy, v in ((2022, 3317), (2023, 25499)):
    pass
for fy, ann, tot, s in ((2024, 211.0, 245654, TS_FY24 + "（中間 80、期末 131；配息率 50.1%）"), (2025, 120.0, 139709, TS_FY26 + "（中間 35、期末 85）"), (2026, 219.0, 252949, TS_FY26 + "；" + DIV_FY26 + "（中間 42、期末 177）")):
    f(f"dps.fy{fy}", "每股股利（年度合計）", ann, "日圓", f"FY3/{fy}", "J-GAAP", s, "Verified")
    f(f"divtot.fy{fy}", "股利總額", tot, "百萬日圓", f"FY3/{fy}", "J-GAAP", s, "Verified")
f("dps.int27", "FY3/2027 中間股利（2026-09-30 基準日；已公告，2026-11-05）", 76.0, "日圓", "FY3/2027 中間", "公司公告", TS_H127 + "；" + SM_H127, "Verified")
f("dps.fy27f", "FY3/2027 年度股利預告 162（中間 76＋期末 86；期末預告已於 2026-11-05 修訂）", 162.0, "日圓", "FY3/2027 公司預告", "公司預告", TS_H127 + "（股利表版面混亂，由摘要器就欄位位置推讀；主串須以原文核對）", "Interested-party", IV)
f("div.policy", "配息政策：合併營業利益 40% 或配息率 60%（取較高者，字面為摘要器轉述）；FY3/2026 實際配息率 59.6%（252,949÷424,056）", 0.60, "比率", "FY3/2026 配息公告", "公司政策", DIV_FY26, "Interested-party", IV)
f("payout.fy26", "FY3/2026 配息率（股利總額 ÷ 歸屬淨利）", 252949 / 424056, "比率", "FY3/2026", "252,949 ÷ 424,056", TS_FY26, "Derived")

# ---- 銷售類別（公司只有單一應報導部門；類別為決算說明資料的營收分類）----
plat = {2022: (1639.2, SM_FY23), 2023: (1544.9, SM_FY24 + "；" + SM_FY23), 2024: (1567.8, SM_FY24 + "；" + SM_FY25), 2025: (1083.5, SM_FY25 + "；" + SM_FY26), 2026: (2239.541, SM_FY26 + "；" + AR26 + "（p.19：2,239,541 百萬日圓）")}
for fy, (v, s) in plat.items():
    f(f"plat.fy{fy}", "Dedicated video game platform 營收（硬體＋軟體）", v, "十億日圓", f"FY3/{fy}", "公司銷售類別（決算說明資料）", s, "Verified")
ipo = {2022: (56.1, "Mobile, IP related income 53.3＋playing cards 等 2.7（四捨五入；net sales 減 platform 為 56.1）", SM_FY23), 2023: (56.7, "Mobile, IP 51.0＋playing cards 等 5.6", SM_FY24 + "；" + SM_FY23),
       2024: (104.0, "Mobile, IP 92.7＋Others 11.2", SM_FY24 + "；" + SM_FY25), 2025: (81.3, "Mobile, IP 67.6＋Others 13.7", SM_FY25 + "；" + SM_FY26), 2026: (73.5, "IP related income, etc.（公司於 FY3/2026 起合併為一欄）", SM_FY26 + "；" + AR26)}
for fy, (v, b, s) in ipo.items():
    f(f"ip.fy{fy}", "Mobile・IP related income, etc.（含 playing cards 與其他）", v, "十億日圓", f"FY3/{fy}", b, s, "Verified")
hwp = {2022: (0.484, SM_FY23), 2023: (0.456, SM_FY24 + "；" + SM_FY23), 2024: (0.436, SM_FY24), 2025: (0.437, SM_FY26 + "（slide 7：FY25 43.7%→FY26 66.7%；250508_5e 摘要器曾把 43.7% 與 73.0% 標反）"), 2026: (0.667, SM_FY26)}
for fy, (v, s) in hwp.items():
    f(f"hwp.fy{fy}", "硬體占 Dedicated video game platform 營收比例", v, "比率", f"FY3/{fy}", "公司揭露（決算說明資料 slide 5／7）", s, "Verified")
fpp = {2022: (0.788, SM_FY23), 2023: (0.791, SM_FY24 + "；" + SM_FY23), 2024: (0.812, SM_FY24), 2025: (0.730, SM_FY26 + "（slide 7）"), 2026: (0.747, SM_FY26)}
for fy, (v, s) in fpp.items():
    f(f"fpp.fy{fy}", "第一方軟體占 platform 軟體銷售比例（公司稱 first-party software proportion）", v, "比率", f"FY3/{fy}", "公司揭露；分母為軟體銷售（營收基礎，非本數）以決算說明資料文字為準，摘要器未逐字確認", s, "Verified")
dig = {2022: (359.6, 0.426, SM_FY23), 2023: (405.2, 0.482, SM_FY24 + "；" + SM_FY23), 2024: (443.3, 0.502, SM_FY24), 2025: (326.0, 0.535, SM_FY25 + "；" + SM_FY26), 2026: (407.6, 0.546, SM_FY26 + "；" + AR26 + "（p.16：digital sales ¥407.6bn，+25.0%）")}
for fy, (v, r, s) in dig.items():
    f(f"dig.fy{fy}", "Digital sales（含下載版、追加內容、Nintendo Switch Online 等）", v, "十億日圓", f"FY3/{fy}", "公司揭露", s, "Verified")
    f(f"digp.fy{fy}", "Digital 占 platform 軟體銷售比例", r, "比率", f"FY3/{fy}", "公司揭露", s, "Verified")
f("dig.dlv.fy26", "下載版（套裝軟體的下載版）占 digital sales：FY3/2025 46.9%、FY3/2026 52.2%（追加內容、僅下載軟體、NSO 未分列）", 0.522, "比率", "FY3/2026", "公司揭露", SM_FY26, "Verified")
# 區域（FY3/2026 全部營收；百萬日圓）
for k, nm, v in (("jp", "日本", 534924), ("am", "美洲", 935251), ("eu", "歐洲", 551468), ("ot", "其他", 291405)):
    f(f"reg.{k}.fy26", f"{nm} 營收", v, "百萬日圓", "FY3/2026", "地區營收（決算說明資料 slide 24）", SM_FY26, "Verified")
f("os.fy26", "海外銷售占比（FY3/2026）", 0.769, "比率", "FY3/2026", "決算說明資料 slide 3", SM_FY26, "Verified")
f("os.h127", "海外銷售占比（FY3/2027 上半期；海外 762.4 十億日圓）", 0.789, "比率", "FY3/2027 上半期", "決算短信 p.3；決算說明資料 slide 4", TS_H127 + "；" + SM_H127, "Verified")

# ---- 銷售量（sell-in，百萬台／百萬本）----
sw1 = {2022: (23.06, 235.07, SM_FY23), 2023: (17.97, 213.96, SM_FY24 + "；" + SM_FY23), 2024: (15.70, 199.67, SM_FY24 + "；" + SM_FY25), 2025: (10.80, 155.41, SM_FY25 + "；" + SM_FY26 + "（Switch 硬體 FY26 3.80 為 −64.8%，倒推 FY25 10.80）")}
for fy, (h, s_, src) in sw1.items():
    f(f"u1.hw.fy{fy}", "Nintendo Switch 硬體（sell-in；含 Lite、OLED）", h, "百萬台", f"FY3/{fy}", "sell-in", src, "Verified")
    f(f"u1.sw.fy{fy}", "Nintendo Switch 軟體（sell-in；不含內含式捆綁）", s_, "百萬本", f"FY3/{fy}", "sell-in", src, "Verified")
# 世代循環類比（Switch 發售後各年；2026-12-07 補取，WebFetch 摘要轉錄；FY3/2018 數字的表格欄位對應為摘要器推定，以累計 34.74＝2.74＋15.05＋16.95 互核）
AR21 = P + "2021/annual2103e.pdf（Annual Report 2021 p.13）"; TS19 = P + "2019/190425e.pdf（決算短信 FY3/2019 p.14）"; AR20 = P + "2020/annual2003e.pdf（Annual Report 2020 p.13）"
for fy, h, s_, src in ((2018, 15.05, 63.51, TS19), (2019, 16.95, 118.55, TS19), (2020, 21.03, 168.72, AR20), (2021, 28.83, 230.88, AR21)):
    f(f"u1.hw.fy{fy}", "Nintendo Switch 硬體（sell-in；世代循環類比用，Hist 頁不列）", h, "百萬台", f"FY3/{fy}", "sell-in", src, "Verified")
    f(f"u1.sw.fy{fy}", "Nintendo Switch 軟體（sell-in；世代循環類比用）", s_, "百萬本", f"FY3/{fy}", "sell-in", src, "Verified")
f("u1.hw.cum2019", "Nintendo Switch 硬體累計 sell-in（至 FY3/2019 末）", 34.74, "百萬台", "FY3/2019 末", "sell-in", TS19, "Verified")
f("u1.hw.fy2026", "Nintendo Switch 硬體（sell-in）", 3.80, "百萬台", "FY3/2026", "sell-in", SM_FY26 + "；" + AR26 + "（p.16）", "Verified")
f("u1.sw.fy2026", "Nintendo Switch 軟體（sell-in）", 136.91, "百萬本", "FY3/2026", "sell-in", SM_FY26 + "；" + AR26 + "（p.16）", "Verified")
f("u2.hw.fy2026", "Nintendo Switch 2 硬體（sell-in；2025-06-05 發售）", 19.86, "百萬台", "FY3/2026", "sell-in", SM_FY26 + "；" + AR26 + "（p.16）", "Verified")
f("u2.sw.fy2026", "Nintendo Switch 2 軟體（sell-in）", 48.71, "百萬本", "FY3/2026", "sell-in", SM_FY26 + "；" + AR26 + "（p.16）", "Verified")
q = {"u2.hw": [5.82, 4.54, 7.01, 2.49], "u1.hw": [0.98, 0.91, 1.36, 0.56], "u2.sw": [8.67, 11.95, 17.31, 10.79], "u1.sw": [24.40, 37.17, 47.37, 27.98]}
nm = {"u2.hw": "Switch 2 硬體", "u1.hw": "Switch 硬體", "u2.sw": "Switch 2 軟體", "u1.sw": "Switch 軟體"}
for k, vs in q.items():
    for i, v in enumerate(vs, 1):
        f(f"{k}.q{i}fy26", nm[k] + f" FY3/2026 第 {i} 季", v, "百萬" + ("台" if "hw" in k else "本"), f"FY3/2026 Q{i}", "sell-in（決算說明資料圖表值，摘要器彙整）", SM_FY26 + "；" + SM_H127, "Verified")
q27 = {"u2.hw": [3.82, 2.67], "u1.hw": [0.66, 0.61], "u2.sw": [9.46, 15.03], "u1.sw": [33.81, 31.92]}
for k, vs in q27.items():
    for i, v in enumerate(vs, 1):
        f(f"{k}.q{i}fy27", nm[k] + f" FY3/2027 第 {i} 季", v, "百萬" + ("台" if "hw" in k else "本"), f"FY3/2027 Q{i}", "sell-in（決算說明資料圖表值）", SM_H127, "Verified")
for k, v, u in (("u2.hw.h127", 6.49, "百萬台"), ("u1.hw.h127", 1.27, "百萬台"), ("u2.sw.h127", 24.49, "百萬本"), ("u1.sw.h127", 65.73, "百萬本"),
                ("u2.hw.h126", 10.36, "百萬台"), ("u1.hw.h126", 1.89, "百萬台"), ("u2.sw.h126", 20.62, "百萬本"), ("u1.sw.h126", 61.56, "百萬本")):
    f(k, nm[k[:5]] + (" FY3/2027 上半期" if "h127" in k else " FY3/2026 上半期"), v, u, "FY3/2027 上半期" if "h127" in k else "FY3/2026 上半期", "sell-in", TS_H127 + "；" + SM_H127, "Verified")
f("cum.u2.hw", "Switch 2 硬體累計（至 2026-09-30）", 26.35, "百萬台", "2026-09-30", "公司累計表", HS, "Verified")
f("cum.u2.sw", "Switch 2 軟體累計（至 2026-09-30）", 73.21, "百萬本", "2026-09-30", "公司累計表", HS, "Verified")
f("cum.u1.hw", "Switch 硬體累計（至 2026-09-30）", 157.20, "百萬台", "2026-09-30", "公司累計表", HS, "Verified")
f("cum.u1.sw", "Switch 軟體累計（至 2026-09-30）", 1593.87, "百萬本", "2026-09-30", "公司累計表", HS, "Verified")
f("top.h127", "FY3/2027 上半期主要作品：Tomodachi Life: Living the Dream 8.81、Rhythm Heaven Groove 2.89、Splatoon Raiders 2.42、Mario Kart World 1.78（百萬本）", 8.81, "百萬本", "FY3/2027 上半期", "決算說明資料 slide 5", SM_H127, "Verified")
f("sell.gt25", "Switch 2 sell-through 於 2026 年 10 月底超過 2,500 萬台；全平台年度使用者近 1.3 億（經營層說法）", 25.0, "百萬台", "2026-10 底", "管理層說法", BRF_H127 + "；" + QA_H127, "Interested-party", IV)
# 公司 FY3/2027 指引與計畫（Interested-party；不作基準）
for k, nm_, v, u in (("guid.rev27", "營收", 2050000, "百萬日圓"), ("guid.oi27", "營業利益", 370000, "百萬日圓"), ("guid.ord27", "經常利益", 430000, "百萬日圓"), ("guid.ni27", "歸屬淨利", 310000, "百萬日圓"), ("guid.eps27", "EPS", 268.90, "日圓")):
    f(k, "公司 FY3/2027 指引：" + nm_ + "（2026-05-08 公布；2026-11-05 維持）", v, u, "FY3/2027", "公司指引（只作參照，不作基準）", TS_FY26 + "；" + TS_H127, "Interested-party", IV)
for k, nm_, v, u in (("guid.u2hw", "Switch 2 硬體", 16.50, "百萬台"), ("guid.u2sw", "Switch 2 軟體", 60.00, "百萬本"), ("guid.u1hw", "Switch 硬體", 2.00, "百萬台"), ("guid.u1sw", "Switch 軟體", 105.00, "百萬本")):
    f(k, "公司 FY3/2027 計畫銷量：" + nm_, v, u, "FY3/2027", "公司計畫（Interested-party）；2026-05-08 與 2026-11-05 同", SM_FY26 + "；" + SM_H127, "Interested-party", IV)
f("guid.fx27", "公司 FY3/2027 匯率假設：150 日圓/美元、175 日圓/歐元", 150.0, "日圓/US$", "FY3/2027", "公司假設（Interested-party）", SM_FY26 + "；" + SM_H127, "Interested-party", IV)
f("guid.cost27", "公司 FY3/2027 計畫已含零組件（特別是記憶體）漲價與關稅衝擊約 100.0 十億日圓於營業成本（預測項，非實績）", 100.0, "十億日圓", "FY3/2027", "公司計畫（Interested-party）", SM_FY26 + "（slide 10）；" + SM_Q1 + "（slide 10）", "Interested-party", IV)
f("guid.rd27", "公司 FY3/2027 計畫：研發費 190,000、廣告費 120,000、資本支出 75,000、折舊 11,000（百萬日圓；資本支出口徑為決算說明資料定義）", 190000, "百萬日圓", "FY3/2027", "公司計畫（Interested-party）", SM_FY26 + "（slide 24）", "Interested-party", IV)
f("guid.hw.price", "Switch 2 調價：日本 49,980→59,980 日圓（2026-05-25）；美國 US$449.99→499.99、歐洲 €469.99→499.99（2026-09-01）", 59980, "日圓", "2026-05／2026-09", "公司公告（決算說明資料 slide 11）", SM_FY26 + "；" + BRF_H127, "Verified")
f("tariff.refund", "第 1 季認列美國 IEEPA 關稅退款約 300 百萬美元，列為營業成本減項（H1 決算短信文字亦述及，未給金額）", 300.0, "百萬美元", "FY3/2027 第 1 季", "公司揭露（決算說明資料 slide 3）", SM_Q1 + "；" + TS_H127, "Verified")
f("cost.q.h2", "管理層（Furukawa）：下半期零組件漲價衝擊會比上半期大；採購成本上升隨庫存出貨逐步反映；成本小幅上升時盡量維持售價不變", "文字", "文字", "2026-11-06", "簡報會 Q&A（Q3、Q5）", QA_H127, "Interested-party", IV)
# ---- 營運、費用 ----
for fy, v, s in ((2022, 102.1, SM_FY23), (2023, 110.0, SM_FY24 + "；" + SM_FY23), (2024, 137.7, SM_FY24 + "；" + SM_FY25), (2025, 143.788, SM_FY25 + "；" + SM_FY26), (2026, 177.892, SM_FY26 + "；" + AR26 + "（p.20：177.8）")):
    f(f"rd.fy{fy}", "研發費（R&D expenses；列於銷管費內）", v, "十億日圓", f"FY3/{fy}", "公司揭露", s, "Verified")
for fy, v, s in ((2022, 93.8, SM_FY23), (2023, 94.9, SM_FY24 + "；" + SM_FY23), (2024, 104.3, SM_FY24 + "；" + SM_FY25), (2025, 86.575, SM_FY25 + "；" + SM_FY26), (2026, 144.684, SM_FY26)):
    f(f"ad.fy{fy}", "廣告費（advertising expenses；列於銷管費內）", v, "十億日圓", f"FY3/{fy}", "公司揭露", s, "Verified")
f("rd.h127", "研發費 FY3/2027 上半期", 96.238, "十億日圓", "FY3/2027 上半期", "決算說明資料 slide 8", SM_H127, "Verified")
f("rd.h126", "研發費 FY3/2026 上半期", 82.420, "十億日圓", "FY3/2026 上半期", "決算說明資料 slide 8", SM_H127, "Verified")
f("ad.h127", "廣告費 FY3/2027 上半期", 53.372, "十億日圓", "FY3/2027 上半期", "決算說明資料 slide 8", SM_H127, "Verified")
f("ad.h126", "廣告費 FY3/2026 上半期", 64.655, "十億日圓", "FY3/2026 上半期", "決算說明資料 slide 8", SM_H127, "Verified")
for fy, v, s in ((2022, 10.527, TS_FY23), (2023, 11.040, TS_FY24 + "；" + TS_FY23), (2024, 17.856, TS_FY24), (2025, 15.361, TS_FY26), (2026, 15.854, TS_FY26)):
    f(f"da.fy{fy}", "折舊攤銷（現金流量表「Depreciation」）", v, "十億日圓", f"FY3/{fy}", "J-GAAP 現金流量表", s, "Verified")
for fy, v, s in ((2022, 7.587, TS_FY23), (2023, 22.190, TS_FY24 + "；" + TS_FY23), (2024, 16.123, TS_FY24), (2025, 19.008, TS_FY26), (2026, 27.169, TS_FY26)):
    f(f"capex.fy{fy}", "資本支出（現金流量表「購入有形固定資產與無形資產」）", v, "十億日圓", f"FY3/{fy}", "J-GAAP 現金流量表（有形與無形未分列）", s, "Verified")
f("capex.deck.fy26", "資本支出（決算說明資料口徑；FY3/2025 為 39.275；與現金流量表口徑差約 1.8–2.1 倍，原因未查明）", 49.293, "十億日圓", "FY3/2026", "決算說明資料 slide 24", SM_FY26 + "；" + AR26 + "（p.22：¥49,293 million）", "Verified")
f("da.deck.fy26", "折舊（決算說明資料口徑；FY3/2025 為 10.474；與現金流量表 15.854 不同，原因未查明）", 12.286, "十億日圓", "FY3/2026", "決算說明資料 slide 24", SM_FY26, "Verified")
for fy, v in ((2022, 6717), (2023, 7317), (2024, 7724), (2025, 8205), (2026, 8666)):
    f(f"emp.fy{fy}", "連結員工數（期末）", v, "人", f"FY3/{fy}", "公司揭露（Annual Report p.3）", AR26, "Verified")
for fy, v in ((2022, 112.34), (2023, 135.38), (2024, 144.52), (2025, 152.48), (2026, 150.72)):
    f(f"fx.fy{fy}", "USD/JPY 期間平均匯率", v, "日圓/US$", f"FY3/{fy}", "公司揭露（決算說明資料）", SM_FY23 if fy == 2022 else (SM_FY24 if fy in (2023, 2024) else SM_FY26), "Verified")
f("fx.h127", "USD/JPY 平均匯率（FY3/2027 上半期）", 159.29, "日圓/US$", "FY3/2027 上半期", "公司揭露", SM_H127, "Verified")
f("fx.h126", "USD/JPY 平均匯率（FY3/2026 上半期）", 145.98, "日圓/US$", "FY3/2026 上半期", "公司揭露", SM_H127, "Verified")
f("fx.eff.h127", "匯率對 FY3/2027 上半期營收的影響約 +63.1 十億日圓、對營業利益約 +22.2 十億日圓", 63.1, "十億日圓", "FY3/2027 上半期", "公司揭露", SM_H127, "Verified")
# ---- FY3/2027 上半期與上年同期（合併）----
h = {"rev.h127": 966041, "rev.h126": 1099565, "gp.h127": 486459, "gp.h126": 398466, "cogs.h127": 479581, "cogs.h126": 701099, "sga.h127": 269959, "sga.h126": 253284, "oi.h127": 216500, "oi.h126": 145181,
     "ord.h127": 300676, "ord.h126": 236040, "pti.h127": 300674, "pti.h126": 268238, "tax.h127": 79748, "tax.h126": 69291, "ni.h127": 220917, "ni.h126": 198936, "int.h127": 26731, "int.h126": 22752,
     "eq.h127": 60822, "eq.h126": 44173, "fxl.h127": -7258, "fxl.h126": 18495}
for k, v in h.items():
    per = "FY3/2027 上半期（2026-04～09）" if k.endswith("h127") else "FY3/2026 上半期（2025-04～09）"
    f(k, {"rev": "營收", "gp": "毛利", "cogs": "營業成本", "sga": "銷管費", "oi": "營業利益", "ord": "經常利益", "pti": "稅前利益", "tax": "所得稅", "ni": "歸屬淨利", "int": "利息收入", "eq": "權益法投資收益", "fxl": "匯兌損益（正＝利益）"}[k.split(".")[0]], v, "百萬日圓", per, "J-GAAP 合併", TS_H127, "Verified")
f("eps.h127", "EPS（FY3/2027 上半期）", 191.63, "日圓", "FY3/2027 上半期", "J-GAAP", TS_H127, "Verified")
f("eps.h126", "EPS（FY3/2026 上半期）", 170.87, "日圓", "FY3/2026 上半期", "J-GAAP", TS_H127, "Verified")
for k, v, per in (("rev.q1fy27", 517.8, "FY3/2027 第 1 季"), ("rev.q1fy26", 572.3, "FY3/2026 第 1 季"), ("gp.q1fy27", 281.3, "FY3/2027 第 1 季"), ("oi.q1fy27", 142.5, "FY3/2027 第 1 季")):
    f(k, "季度 " + k.split(".")[0], v, "十億日圓", per, "公司揭露", SM_Q1, "Verified")
f("hwp.h127", "硬體占 platform 營收比例（FY3/2027 上半期；上年同期 73.2%）", 0.545, "比率", "FY3/2027 上半期", "公司揭露（決算說明資料 slide 7）", SM_H127, "Verified")
f("hwp.h126", "硬體占 platform 營收比例（FY3/2026 上半期）", 0.732, "比率", "FY3/2026 上半期", "公司揭露", SM_H127, "Verified")
f("fpp.h127", "第一方軟體占比（FY3/2027 上半期；上年同期 67.2%）", 0.766, "比率", "FY3/2027 上半期", "公司揭露", SM_H127, "Verified")
f("dig.h127", "Digital sales（FY3/2027 上半期；上年同期 155.5）", 249.6, "十億日圓", "FY3/2027 上半期", "公司揭露", SM_H127 + "；" + TS_H127, "Verified")
f("dig.h126", "Digital sales（FY3/2026 上半期）", 155.5, "十億日圓", "FY3/2026 上半期", "公司揭露", SM_H127, "Verified")
f("digp.h127", "Digital 占 platform 軟體銷售比例（FY3/2027 上半期；上年同期 54.5%）", 0.607, "比率", "FY3/2027 上半期", "公司揭露", SM_H127, "Verified")
f("digp.h126", "Digital 占 platform 軟體銷售比例（FY3/2026 上半期）", 0.545, "比率", "FY3/2026 上半期", "公司揭露", SM_H127, "Verified")
f("ip.h127", "IP related income, etc.（FY3/2027 上半期；含 The Super Mario Galaxy Movie 相關收入，電影金額未分列）", 62.7, "十億日圓", "FY3/2027 上半期", "公司揭露（決算短信 p.3；決算說明資料 slide 4）", TS_H127 + "；" + SM_H127, "Verified")
f("ip.h126", "IP related income, etc.（FY3/2026 上半期）", 33.3, "十億日圓", "FY3/2026 上半期", "公司揭露", SM_H127, "Verified")
f("ip.q1fy27", "IP related income, etc.（FY3/2027 第 1 季；上年同期 16.7）", 34.8, "十億日圓", "FY3/2027 第 1 季", "公司揭露", SM_Q1, "Verified")
f("ip.note", "IP 相關收入定義：電影與影像、智慧型裝置內容、權利金、周邊（決算說明資料 slide 22）；《The Legend of Zelda》真人電影與後續影像內容為經營層公開計畫（日期未查）", "文字", "文字", "2026-11", "公司揭露", SM_Q1 + "；" + QA_H127, "Interested-party", IV)
# ---- 資產負債（2026-03-31 與 2026-09-30）----
bs = {"cash.fy26": (1791.802, "現金及存款（2026-03-31）", TS_FY26), "cash.h127": (1553.865, "現金及存款（2026-09-30）", TS_H127),
      "sec.fy26": (425.054, "有價證券（短期；2026-03-31）", TS_FY26), "sec.h127": (374.591, "有價證券（短期；2026-09-30）", TS_H127),
      "ar.fy26": (147.485, "應收帳款（2026-03-31）", TS_FY26), "ar.h127": (177.137, "應收帳款（2026-09-30）", TS_H127),
      "inv.fy26": (539.804, "存貨（2026-03-31）", TS_FY26), "inv.h127": (814.570, "存貨（2026-09-30）", TS_H127),
      "ap.fy26": (236.082, "應付帳款（2026-03-31）", TS_H127), "ap.h127": (370.654, "應付帳款（2026-09-30）", TS_H127),
      "invsec.fy26": (420.875, "投資有價證券（非流動；含權益法投資；2026-03-31）", TS_FY26 + "；" + TS_H127), "invsec.h127": (510.023, "投資有價證券（非流動；含權益法投資；2026-09-30）", TS_H127),
      "mi.fy26": (1.155, "非控制權益（2026-03-31）", TS_FY26), "mi.h127": (1.229, "非控制權益（2026-09-30）", TS_H127),
      "ta.h127": (3936.480, "總資產（2026-09-30）", TS_H127), "na.h127": (2983.541, "淨資產（2026-09-30）", TS_H127), "tsy.h127": (-341.626, "庫藏股（淨資產科目；2026-09-30）", TS_H127),
      "ap.fy25": (156.4, "應付帳款（2025-03-31；2026-03-31 值 236.082 減 FY3/2026 現金流量表應付變動 79.700 的倒推）", TS_FY26), "ar.fy25": (65.180, "應收帳款（2025-03-31）", TS_FY26), "inv.fy25": (486.428, "存貨（2025-03-31）", TS_FY26),
      "tax.pay.h127": (66.671, "應付所得稅（2026-09-30）", TS_H127), "ppe.h127": (145.638, "有形固定資產（2026-09-30）", TS_H127)}
for k, (v, nm_, s) in bs.items():
    f(k, nm_, v, "十億日圓", "期末", "J-GAAP 資產負債表", s, "Derived" if k == "ap.fy25" else "Verified")
f("debt.h127", "借款：資產負債表（決算短信 p.4）無借款科目；決算短信不列有息負債；資料商稱「1.97 兆現金、無負債」（摘要器；未讀有價證券報告書）", 0.0, "十億日圓", "2026-09-30", "決算短信負債科目無借款；資料商二源", TS_H127 + "；" + SA_ST, "Derived")
f("lease.h127", "租賃負債：決算短信簡明資產負債表未單列（併入其他負債）；有價證券報告書未讀", 0.0, "十億日圓", "2026-09-30", "未找到（新聞稿未列，不是「未揭露」）", TS_H127, "Assumed")
SR26 = "https://finance-frontend-pc-dist.west.edge.storage-yahoo.jp/securities-report/20260625/S100Y9NX.pdf（有價證券報告書 FY3/2026，2026-06-25 提出；2026-12-07 WebFetch 讀原文）"
f("lease.fy26", "租賃負債合計（流動 1,895＋非流動 5,617 百萬日圓；借入金等明細表 p.81；2026-03-31；半期報告書未讀）", 7.512, "十億日圓", "2026-03-31", "有價證券報告書；無短期借入金、無社債（社債明細表「該當事項はありません」）", SR26, "Verified")
f("aff.h127", "非連結子公司及關聯公司帳面值估計（2026-09-30）：3 月底 278.251＋上半年權益法投資利益 60.822＋權益法適用公司其他綜合損益 6.259", 345.332, "十億日圓", "2026-09-30", "推算（上限；未扣關聯公司可能的配息）", "任天堂 2026 年 4–9 月決算短信第 4–5 頁與半期報告書第 13–14 頁", "Derived")
f("aff.fy26", "投資有價證券：非連結子公司及關聯公司（含多家，非僅 The Pokémon Company；2026-03-31；p.61）", 278.251, "十億日圓", "2026-03-31", "有價證券報告書；前一年 192.921；Pokémon 單獨帳面值未列", SR26, "Verified")
f("sh.iss", "發行股數（2026-09-30；2026-03-31 相同；含庫藏）", 1287.260, "百萬股", "2026-09-30", "含庫藏股", TS_H127, "Verified")
f("sh.trs", "庫藏股數（2026-09-30；2026-03-31 為 134.431295）", 134.341050, "百萬股", "2026-09-30", "含員工股票信託（若有）", TS_H127, "Verified")
f("sh.out", "流通股數（發行減庫藏；2026-09-30＝評價日）", 1287.260 - 134.341050, "百萬股", "2026-09-30", "決算短信期末股數", TS_H127, "Verified")
f("sh.avg.h127", "上半期平均流通股數（FY3/2027）", 1152.849409, "百萬股", "FY3/2027 上半期", "決算短信", TS_H127, "Verified")
f("sh.dil", "稀釋 EPS：決算短信列「—」（無潛在稀釋證券）；未見股票選擇權或 RSU 揭露", 0.0, "比率", "FY3/2027 上半期", "決算短信", TS_H127, "Verified")
f("bb.fy26", "FY3/2026 庫藏股買回 99,935 百萬日圓（2026-03-03 取得 11.43 百萬股，註銷於 2026-03-31）", 99.935, "十億日圓", "FY3/2026", "現金流量表；決算說明資料 slide 22", TS_FY26 + "；" + SM_FY26, "Verified")
f("cfo.fy26", "營業現金流（FY3/2026；FY3/2025 為 12.069，因存貨增加 333.837）", 289.789, "十億日圓", "FY3/2026", "J-GAAP 現金流量表", TS_FY26, "Verified")
f("wc.fy26", "營運資金變動（應收 −74.786、存貨 −27.591、應付 +79.700；FY3/2026）", -22.677, "十億日圓", "FY3/2026", "J-GAAP 現金流量表三項加總（Derived）", TS_FY26, "Derived")
f("wc.fy25", "營運資金變動（應收 +27.876、存貨 −333.837、應付 +57.564；FY3/2025）", -248.397, "十億日圓", "FY3/2025", "J-GAAP 現金流量表三項加總（Derived）", TS_FY26, "Derived")
f("split", "股票分割：2022-10-01 一拆十（FY3/2023 起 EPS 為分割後口徑）；其後至 2026-12-07 未見新分割；FY3/2026 末註銷庫藏 11.43 百萬股", "10-for-1", "文字", "2022-10-01", "決算短信註記", TS_FY24, "Verified")
# ---- 價格、貝它、共識 ----
f("beta.sa", "Beta（5 年；stockanalysis；頁面更新 2026-10-19）", 0.21, "—", "2026-10-19", "5Y monthly", SA_ST, "Verified")
f("beta.yh", "Beta（Yahoo Finance 統計頁）：頁面欄位顯示「--」，無值（investing.com 抓取被站台拒絕）", "未找到", "文字", "2026-11-15", "無", "https://finance.yahoo.com/quote/7974.T/key-statistics/（快取讀取 2026-11-15）", "Assumed")
f("cons.tp", "賣方平均目標價（27 家；S&P Global 經 stockanalysis；頁面 2026-09-26，早於 H1 決算）", 10237.0, "日圓", "2026-09-26", "平均；中位 10,000、低 5,000、高 21,260；評等 買進以上 17／持有 7／賣出 3", SA_FC, "Interested-party", IV_SV)
f("cons.rev27", "賣方營收共識 FY3/2027（頁面 2026-09-26，早於 H1 決算）", 2320.0, "十億日圓", "FY3/2027", "平均（高 3,200、低 2,100，三位有效數字）", SA_FC, "Interested-party", IV_SV)
f("cons.eps27", "賣方 EPS 共識 FY3/2027（頁面 2026-09-26；高 674.00、低 268.89）", 375.43, "日圓", "FY3/2027", "平均", SA_FC, "Interested-party", IV_SV)
f("cons.rev28", "賣方營收／EPS 共識 FY3/2028：頁面付費牆（Pro），未取得", "未找到", "文字", "FY3/2028", "付費牆", SA_FC, "Assumed")
# 同業 Beta：Capcom 研究包 2026-11-29 讀自 stockanalysis；本代理未重取
for tk, nm_, v in (("capcom", "Capcom", 0.49), ("konami", "Konami", 0.38), ("squareenix", "Square Enix", 0.33), ("bandainamco", "Bandai Namco", 0.11), ("koeitecmo", "Koei Tecmo", 0.28), ("nexon", "Nexon", 0.57), ("ttwo", "Take-Two", 0.92)):
    f(f"peer.beta.{tk}", f"{nm_} Beta（5 年；資料商）", v, "—", "2026-08～11（頁面日各異）", "資料商 5Y monthly；本代理未重取", CAPF, "Derived")
# ---- AI 相關揭露 ----
f("ai.policy", "管理層（Furukawa）：生成式 AI「可以更有創意」但有智慧財產權疑慮；任天堂有數十年 know-how，將保持彈性；AI 類技術長期用於敵方角色動作控制（2024 年 6 月底股東問答，媒體轉述）", "文字", "文字", "2024-07-03 報導", "管理層說法（媒體轉述；未取得任天堂公布的問答原文）", GR, "Interested-party", IV)
f("ai.qa2026", "Beppu（簡報會 Q1）：「網際網路與 AI 等技術大幅增加了全球可得的數位內容量」；問答摘要未直接談生成式 AI 於開發；AI 成本、AI 營收、token 用量：未找到", "文字", "文字", "2026-11-06", "簡報會問答摘要", QA_H127, "Interested-party", IV)
f("ai.units", "AI 營收、AI 專案成本、AI 推論成本、因 AI 減少之人數：未找到（公司未揭露）；年報可見文字至 p.34 未見 AI 於開發的討論", "未找到", "文字", "—", "—", AR26, "Assumed")


def main():
    with open(os.path.join(HERE, "data", "facts_nintendo.csv"), "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        for x in F:
            w.writerow([x["metric"], x["value"], x["unit"], x["period"], x["basis"], x["source"], x["date"], x["tag"], x["incentive"]])
    json.dump(F, open(os.path.join(HERE, "data", "facts_nintendo.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    bad = [x["id"] for x in F if x["tag"] not in ("Verified", "Interested-party", "Analogy", "Assumed", "Derived") or (x["tag"] == "Interested-party" and not x["incentive"])]
    ids = [x["id"] for x in F]
    dup = {i for i in ids if ids.count(i) > 1}
    assert not bad and not dup, (bad, dup)
    val = {x["id"]: x["value"] for x in F}
    for fy in (2022, 2023, 2024, 2025, 2026):
        s = val[f"plat.fy{fy}"] + val[f"ip.fy{fy}"]; t = val[f"rev.fy{fy}"] / 1000
        print(f"FY3/{fy} platform＋IP {s:.3f} − 合併 {t:.3f} = {s - t:+.3f}")
    for fy in (2022, 2023, 2024, 2025, 2026):
        g = val[f"rev.fy{fy}"] - val[f"cogs.fy{fy}"]; print(f"FY3/{fy} 毛利 {g} − 銷管 {val[f'sga.fy{fy}']} − 營業利益 {val[f'oi.fy{fy}']} = {g - val[f'sga.fy{fy}'] - val[f'oi.fy{fy}']}")
    print("H1 FY27：毛利核對", val["rev.h127"] - val["cogs.h127"] - val["gp.h127"], "營業利益核對", val["gp.h127"] - val["sga.h127"] - val["oi.h127"])
    print("S2 累計硬體核對", round(val["u2.hw.fy2026"] + val["u2.hw.h127"] - val["cum.u2.hw"], 3), "S2 累計軟體", round(val["u2.sw.fy2026"] + val["u2.sw.h127"] - val["cum.u2.sw"], 3))
    print(f"事實 {len(F)} 筆")


if __name__ == "__main__":
    main()
