#!/usr/bin/env python3
"""萬代南夢宮（Bandai Namco Holdings，東證 7832）事實總帳：產生 data/facts_bandainamco.csv 與 data/facts_bandainamco.json（建置腳本讀 json）。
每列：id、指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
金額單位：百萬日圓（除非另註）。會計年度 3 月制：本檔以「結束年」標示，FY3/2026＝2025-04-01～2026-03-31。擷取日一律 2026-12-07。
重要限制：網路擷取經 WebFetch 摘要模型轉錄，PDF 原文未逐字人工核對；補足資料（Complement／Highlights）的子類別表（家庭用遊戲、網路內容、IP 銷售）列標籤在轉錄中遺失，
只有與第二來源（gamebusiness.jp 轉載）數字互核成立者才採用，其餘列為「分不出來」。
用法：python3 software_ai/bandainamco/facts_bandainamco.py
"""
import csv, json, os

HERE = os.path.dirname(os.path.abspath(__file__))
D = "2026-12-07"
BN = "https://www.bandainamco.co.jp/files/ir/financialstatements/pdf/"
YUHO = "萬代南夢宮有價證券報告書 FY3/2026（2026-12-23 讀原檔）"
R26 = BN + "20260513_Result.pdf（決算短信 FY3/2026，2026-05-13）"
R24 = BN + "20240509_Result.pdf（決算短信 FY3/2024，2024-05-09）"
R23 = BN + "20230510_Result.pdf（決算短信 FY3/2023，2023-05-10；FY3/2022 為新分部重編值）"
R22 = BN + "20220511_Result1.pdf（決算短信 FY3/2022，2022-05-11；舊五分部）"
RQ2 = BN + "20261110_Report.pdf（決算短信 FY3/2027 第 2 季，2026-11-10）"
HQ2 = BN + "20261110_Highlights.pdf（補足資料 FY3/2027 第 2 季，2026-11-10；表格列標籤在轉錄中遺失，只用與 GB 互核者）"
PQ2 = BN + "20261110_Presentation_2.pdf（說明資料 FY3/2027 第 2 季，2026-11-10）"
CP26 = BN + "20260513_Complement.pdf（補足資料 FY3/2026，2026-05-13；FY3/2027 年初計畫）"
GB = "https://www.gamebusiness.jp/article/2026/11/10/28613.html（GameBusiness.jp 轉載 FY3/2027 上半期決算，2026-11-10）"
GBZ = "https://gamebiz.jp/news/416340（gamebiz 轉載 FY3/2026 上半期決算與通期上修，2025-11）"
SA_ST = "https://stockanalysis.com/quote/tyo/7832/statistics/"
SA_FC = "https://stockanalysis.com/quote/tyo/7832/forecast/"
YF = "https://finance.yahoo.com/quote/7832.T/key-statistics/"
CAPFACTS = "software_ai/capcom/data/facts_capcom.csv（Capcom 個股模型 v0.2 事實總帳；他家資料夾，只讀）"
IV = "公司自揭 KPI／指引／管理層說法：有呈現成長與可達成的誘因"
IV_SV = "賣方預估／目標價：賣方有維持客戶關係與評等立場的誘因；資料商轉載"

F = []


def f(i, metric, val, unit, period, basis, src, tag, inc=""):
    F.append(dict(id=i, metric=metric, value=val, unit=unit, period=period, basis=basis, source=src, date=D, tag=tag, incentive=inc))


# ---- 合併損益（日本會計準則；3 月制，結束年標示）----
cons = {
    2022: dict(rev=889270, cogs=533004, sga=230769, oi=125496, pti=130882, tax=38295, ni=92752, eps=140.70, src=R22),
    2023: dict(rev=990089, cogs=621433, sga=252183, oi=116472, pti=126215, tax=35870, ni=90345, eps=136.88, src=R24),
    2024: dict(rev=1050210, cogs=679251, sga=280277, oi=90682, pti=146640, tax=45125, ni=101493, eps=153.85, src=R24),
    2025: dict(rev=1241513, cogs=746327, sga=314956, oi=180229, pti=184122, tax=54764, ni=129301, eps=197.88, src=R26),
    2026: dict(rev=1348246, cogs=817074, sga=341654, oi=189517, pti=197699, tax=56773, ni=140651, eps=217.49, src=R26)}
for fy, d in cons.items():
    per = f"FY3/{fy}（{fy - 1}-04-01～{fy}-03-31）"
    for k, nm in (("rev", "合併營收（net sales）"), ("cogs", "營業成本"), ("sga", "銷管費"), ("oi", "營業利益"), ("pti", "稅前利益"), ("tax", "所得稅合計"), ("ni", "歸屬母公司淨利")):
        f(f"{k}.fy{fy}", nm, d[k], "百萬日圓", per, "日本會計準則（J-GAAP）合併", d["src"], "Verified")
    if fy == 2022:
        f("eps.fy2022", "EPS（基本；公司原報 422.09 日圓，按 2023-04-01 一拆三調整為 140.70）", 140.70, "日圓", per, "原報 422.09 ÷ 3（Derived）", R22 + "；" + R23 + "（一拆三 2023-04-01）", "Derived")
    else:
        f(f"eps.fy{fy}", "EPS（基本）", d["eps"], "日圓", per, "J-GAAP；FY3/2023 起為一拆三後口徑", d["src"], "Verified")
f("ord.fy2025", "經常利益", 186470, "百萬日圓", "FY3/2025", "J-GAAP 合併", R26, "Verified")
f("ord.fy2026", "經常利益", 201923, "百萬日圓", "FY3/2026", "J-GAAP 合併", R26, "Verified")
f("gp.fy2026", "毛利", 531172, "百萬日圓", "FY3/2026", "J-GAAP 合併", R26, "Verified")
f("gp.h126", "毛利", 262279, "百萬日圓", "FY3/2026 上半期", "J-GAAP 合併", RQ2, "Verified")
f("gp.h127", "毛利", 300086, "百萬日圓", "FY3/2027 上半期", "J-GAAP 合併", RQ2, "Verified")
for k, nm, v26, v27 in (("rev", "營收", 643816, 728471), ("oi", "營業利益", 105481, 134317), ("ord", "經常利益", 110196, 142682), ("pti", "稅前利益", 110572, 142597), ("ni", "歸屬母公司淨利", 78909, 99511)):
    f(f"{k}.h126", nm, v26, "百萬日圓", "FY3/2026 上半期（2025-04～09）", "J-GAAP 合併", RQ2, "Verified")
    f(f"{k}.h127", nm, v27, "百萬日圓", "FY3/2027 上半期（2026-04～09）", "J-GAAP 合併", RQ2 + "；" + PQ2, "Verified")
f("tax.h127", "所得稅合計", 42385, "百萬日圓", "FY3/2027 上半期", "J-GAAP 合併", RQ2, "Verified")
f("tax.h126", "所得稅合計", 31514, "百萬日圓", "FY3/2026 上半期", "J-GAAP 合併", RQ2, "Verified")
f("eps.h127", "EPS（基本）", 155.14, "日圓", "FY3/2027 上半期", "J-GAAP", RQ2, "Verified")
f("nonop.fy2026", "營業外收益 13,711、營業外費用 1,305（FY3/2026）；特別利益 1,493、特別損失 5,718", 12406, "百萬日圓", "FY3/2026", "營業外收支淨額（經常利益 − 營業利益）", R26, "Verified")
# ---- 分部（總額＝含分部間；FY3/2022 為 FY3/2023 決算短信的新分部重編值）----
SEG = [("t", "Toys and Hobby"), ("d", "Digital"), ("v", "Visual and Music"), ("a", "Amusement"), ("o", "Other")]
seg_tot = {  # FY3/2022..2026 分部總營收（含分部間），百萬日圓
    "t": {2022: 373625, 2023: 447491, 2024: 509880, 2025: 596933, 2026: 673968},
    "d": {2022: 378173, 2023: 385681, 2024: 372667, 2025: 455633, 2026: 476592},
    "v": {2022: 79964, 2023: 81748, 2024: 82468, 2025: 90738, 2026: 95506},
    "a": {2022: 82344, 2023: 104602, 2024: 119667, 2025: 141485, 2026: 152747},
    "o": {2022: 27667, 2023: 31313, 2024: 32358, 2025: 36224, 2026: 38973}}
seg_adj = {2022: -52504, 2023: -60748, 2024: -66830, 2025: -79502, 2026: -89541}
seg_pf = {
    "t": {2022: 52319, 2023: 59538, 2024: 78655, 2025: 102202, 2026: 126938},
    "d": {2022: 69634, 2023: 49339, 2024: 6257, 2025: 68527, 2026: 56682},
    "v": {2022: 8833, 2023: 10645, 2024: 10048, 2025: 11778, 2026: 12181},
    "a": {2022: 4051, 2023: 6038, 2024: 6843, 2025: 8438, 2026: 10106},
    "o": {2022: 347, 2023: 1165, 2024: 988, 2025: 1671, 2026: 2819}}
pf_adj = {2022: -9689, 2023: -10254, 2024: -12111, 2025: -12390, 2026: -19210}
SSRC = {2022: R23, 2023: R24 + "；" + R23, 2024: R24, 2025: R26, 2026: R26}
SEGNAME = {"t": "Toys and Hobby（トイホビー）", "d": "Digital（デジタル）", "v": "Visual and Music（映像音楽；FY3/2024 以前名 IP Production／IPプロデュース）", "a": "Amusement（アミューズメント）", "o": "Other（その他）"}
for k, _ in SEG:
    for fy in range(2022, 2027):
        f(f"seg.{k}.fy{fy}", f"{SEGNAME[k]} 分部營收（含分部間）", seg_tot[k][fy], "百萬日圓", f"FY3/{fy}", "報告分部總營收（外部客戶＋分部間）；FY3/2022 為 FY3/2023 決算短信的新分部重編值", SSRC[fy], "Verified")
        f(f"segpf.{k}.fy{fy}", f"{SEGNAME[k]} 分部利益", seg_pf[k][fy], "百萬日圓", f"FY3/{fy}", "報告分部利益", SSRC[fy], "Verified")
for fy in range(2022, 2027):
    f(f"seg.adj.fy{fy}", "調整額（分部間消除；營收）", seg_adj[fy], "百萬日圓", f"FY3/{fy}", "調整額", SSRC[fy], "Verified")
    f(f"segpf.adj.fy{fy}", "調整額（未分攤公司費用與消除；利益）", pf_adj[fy], "百萬日圓", f"FY3/{fy}", "調整額", SSRC[fy], "Verified")
h1 = {  # 上半期（2025-04～09、2026-04～09）總營收與分部利益
    "t": ((317830, 65035), (412040, 101087)), "d": ((231504, 37386), (217443, 27834)), "v": ((41078, 5359), (41800, 3633)),
    "a": ((75380, 7046), (83525, 7768)), "o": ((18457, 1150), (22352, 1586))}
for k, _ in SEG:
    (s26, p26), (s27, p27) = h1[k]
    f(f"seg.{k}.h126", f"{SEGNAME[k]} 分部營收（含分部間）", s26, "百萬日圓", "FY3/2026 上半期", "報告分部", RQ2, "Verified")
    f(f"seg.{k}.h127", f"{SEGNAME[k]} 分部營收（含分部間）", s27, "百萬日圓", "FY3/2027 上半期", "報告分部", RQ2 + "；" + PQ2, "Verified")
    f(f"segpf.{k}.h126", f"{SEGNAME[k]} 分部利益", p26, "百萬日圓", "FY3/2026 上半期", "報告分部利益", RQ2, "Verified")
    f(f"segpf.{k}.h127", f"{SEGNAME[k]} 分部利益", p27, "百萬日圓", "FY3/2027 上半期", "報告分部利益", RQ2 + "；" + PQ2, "Verified")
f("seg.adj.h126", "調整額（營收）", -40436, "百萬日圓", "FY3/2026 上半期", "調整額", RQ2, "Verified")
f("seg.adj.h127", "調整額（營收）", -48691, "百萬日圓", "FY3/2027 上半期", "調整額", RQ2, "Verified")
f("segpf.adj.h126", "調整額（利益）", -10495, "百萬日圓", "FY3/2026 上半期", "調整額", RQ2, "Verified")
f("segpf.adj.h127", "調整額（利益）", -7591, "百萬日圓", "FY3/2027 上半期", "調整額", RQ2, "Verified")
f("tariff", "Toys and Hobby 美國關稅退還（一次性利益）：第 1 季約 35 億日圓、上半期累計約 42 億日圓", 4.2, "十億日圓", "FY3/2027 上半期", "公司說明資料", PQ2, "Verified")
# ---- Digital 子類別（億日圓位；與 GB 轉載互核：網路內容 1,053／1,172、家庭用遊戲 890／927）----
f("dg.net.h127", "Digital 網路內容（Network Content）銷售額", 105.3, "十億日圓", "FY3/2027 上半期", "公司以億日圓揭露（1,053 億）；與 GB 轉載 105.3 一致", HQ2 + "；" + GB, "Verified")
f("dg.net.h126", "Digital 網路內容銷售額", 117.2, "十億日圓", "FY3/2026 上半期", "1,172 億；GB 轉載 117.2", HQ2 + "；" + GB, "Verified")
f("dg.net.fy2026", "Digital 網路內容銷售額", 228.5, "十億日圓", "FY3/2026", "2,285 億；列標籤依與上半期同列推定（補足資料列標籤在轉錄中遺失；FY3/2026 本身只有補足資料一源）", HQ2, "Derived")
f("dg.home.h127", "Digital 家庭用遊戲（Home Video Games）銷售額", 89.0, "十億日圓", "FY3/2027 上半期", "890 億；GB 轉載 89.0 一致", HQ2 + "；" + GB, "Verified")
f("dg.home.h126", "Digital 家庭用遊戲銷售額", 92.7, "十億日圓", "FY3/2026 上半期", "927 億（GB 轉載未列；補足資料單源）", HQ2, "Derived")
f("dg.home.fy2026", "Digital 家庭用遊戲銷售額", 199.1, "十億日圓", "FY3/2026", "1,991 億；補足資料單源，列標籤依與上半期同列推定", HQ2, "Derived")
f("hu.fy2026", "家庭用遊戲銷售本數（扣除當地化版本；日本 4,208 千本、美洲 15,273、歐洲 26,392）", 45.873, "百萬本", "FY3/2026", "公司定義：不含平台與區域在地化版本，約略值；249 款（含在地化）", HQ2, "Verified")
f("hu.h126", "家庭用遊戲銷售本數（日本 2,286 千、美洲 7,291、歐洲 13,365；126 款）", 22.942, "百萬本", "FY3/2026 上半期", "同上", HQ2, "Verified")
f("hu.h127", "家庭用遊戲銷售本數（日本 1,276 千、美洲 6,138、歐洲 10,494；49 款）；GB 轉載 17.91 百萬本", 17.908, "百萬本", "FY3/2027 上半期", "同上", HQ2 + "；" + GB, "Verified")
f("hu.plan27", "公司 FY3/2027 家庭用遊戲銷售本數預測 37,500 千本（下半期隱含：新作 7.06 百萬、重複銷售 12.52 百萬；PQ2）", 37.5, "百萬本", "FY3/2027 公司預測", "公司預測（Interested-party；不作基準）", HQ2 + "；" + PQ2, "Interested-party", IV)
f("hu.fy2025x", "家庭用遊戲銷售本數 FY3/2025：40,763 千本、FY3/2024：18,171 千本（補足資料表格欄位標籤遺失，期間對應為推定；不入模型）", 40.763, "百萬本", "FY3/2025（推定）", "分不出來：欄位標籤遺失", BN + "20250508_Complement_2.pdf（補足資料 FY3/2025）", "Assumed")
f("dg.cat.fy2025x", "Digital 子類別 FY3/2025：1,951／2,161 億、FY3/2024：1,879／1,515 億、FY3/2023：1,940／1,598 億、FY3/2022：1,855／1,744 億（列標籤遺失，列 1＝網路內容、列 2＝家庭用遊戲為推定；不入模型）", 1951, "億日圓", "FY3/2022–2025（推定）", "分不出來：列標籤遺失", BN + "20250508_Complement_2.pdf；20230510_Complement2.pdf", "Assumed")
f("ip.h127", "IP 銷售（集團，分部間消除前）FY3/2027 上半期：Gundam 1,223 億（去年同期 1,272 億）、ONE PIECE 788 億、DRAGON BALL 700 億；Toys and Hobby 國內 Gundam 589 億", 122.3, "十億日圓", "FY3/2027 上半期", "公司 IP 別銷售（GB 轉載）", GB, "Verified")
f("ip.plan27", "公司 FY3/2027 IP 年度目標（集團）：Gundam 2,400 億、ONE PIECE 1,600 億、DRAGON BALL 1,500 億", 240.0, "十億日圓", "FY3/2027 公司目標", "公司目標（Interested-party）", GB, "Interested-party", IV)
f("am.store", "Amusement 日本既存店銷售（1H FY3/2027）前年同期比 109.7%；Toys and Hobby 扭蛋專門店 661 店（2026-09 末）", 1.097, "比率", "FY3/2027 上半期", "公司說明資料", PQ2, "Verified")
# ---- 公司指引（Interested-party）----
f("guid.rev27", "公司 FY3/2027 指引（2026-11-10 上修）：營收 1,480,000、營業利益 226,000、經常利益 237,000、歸屬淨利 162,000、EPS 252.54", 1480000, "百萬日圓", "FY3/2027", "公司指引（年初 2026-05-13：1,350,000／185,000／130,000）", PQ2 + "；" + RQ2, "Interested-party", IV)
f("guid.oi27", "公司 FY3/2027 營業利益指引", 226000, "百萬日圓", "FY3/2027", "公司指引", PQ2, "Interested-party", IV)
f("guid.ni27", "公司 FY3/2027 歸屬淨利指引", 162000, "百萬日圓", "FY3/2027", "公司指引", PQ2, "Interested-party", IV)
f("guid.seg27", "公司 FY3/2027 分部營收指引（億日圓）：Toys and Hobby 8,400、Digital 4,400、Visual and Music 950、Amusement 1,650、Other 500、消除 −1,100；分部利益 1,700／510／120／100／15／−185", 8400, "億日圓", "FY3/2027", "公司指引", PQ2, "Interested-party", IV)
f("guid.init26", "公司 FY3/2026 指引沿革：年初營收 1,200、營業利益 145（十億日圓）→ 上半期後上修 1,250／165；實績 1,348.2／189.5（高於年初 12.4%／30.7%）", 1200, "十億日圓", "FY3/2026", "公司指引對照實績", GBZ + "；" + R26, "Interested-party", IV)
# ---- 資產負債、股數、現金流 ----
f("cash.h127", "現金及存款", 434680, "百萬日圓", "2026-09-30", "資產負債表", RQ2, "Verified")
f("cash.fy26", "現金及存款", 433262, "百萬日圓", "2026-03-31", "資產負債表", R26 + "；" + RQ2, "Verified")
f("sec.h127", "投資有價證券（非營業權益投資；含上市與非上市）", 179298, "百萬日圓", "2026-09-30", "資產負債表；帳面值", RQ2, "Verified")
f("sec.fy26", "投資有價證券", 161418, "百萬日圓", "2026-03-31", "資產負債表", R26, "Verified")
f("lease.fy26", "租賃負債（非流動）", 12125, "百萬日圓", "2026-03-31", "決算短信與有價證券報告書附屬明細表一致", R26 + "；" + YUHO, "Verified")
f("lease.c.fy26", "租賃負債（流動；一年內到期）", 4069, "百萬日圓", "2026-03-31", "有價證券報告書附屬明細表（借入金等明細表，第 151 頁）", YUHO, "Verified")
f("cash.pledged", "提供擔保的現金及存款", 639, "百萬日圓", "2026-03-31", "有價證券報告書附註（第 119 頁）", YUHO, "Verified")
f("debt.fy26", "借款合計（短期 211＋一年內到期長期 110＋長期 157）", 478, "百萬日圓", "2026-03-31", "有價證券報告書附屬明細表（第 151 頁）", YUHO, "Verified")
f("debt.h127", "借款：決算短信資產負債表未列借款科目（只作紀錄；模型改用 debt.fy26）", 0, "百萬日圓", "2026-09-30", "決算短信未列（非已證實為零）", RQ2, "Derived")
f("mi.h127", "非控制權益", 1342, "百萬日圓", "2026-09-30", "資產負債表", RQ2, "Verified")
f("mi.fy26", "非控制權益", 642, "百萬日圓", "2026-03-31", "資產負債表", R26 + "；" + RQ2, "Verified")
f("sh.issued", "發行股數（含庫藏）", 645.0, "百萬股", "2026-09-30", "2026-04-30 註銷 5,000,000 庫藏股後", RQ2, "Verified")
f("sh.treas", "庫藏股數", 3.453817, "百萬股", "2026-09-30", "期末", RQ2, "Verified")
f("sh.avg", "上半期平均流通股數", 641.443176, "百萬股", "FY3/2027 上半期", "期中平均", RQ2, "Verified")
f("sh.fy26", "期末發行股數 650.0、庫藏 8.634037、期中平均 646.690527（百萬股）", 650.0, "百萬股", "FY3/2026", "年底", R26, "Verified")
f("split", "一拆三（2023-04-01）；FY3/2022 EPS 原報 422.09 為拆分前", 3, "倍", "2023-04-01", "股票分割", R23, "Verified")
f("dps.fy26", "每股股利 73 日圓（中間 23、期末 50）；FY3/2025 71（11／60）；配息率 33.6%／35.9%", 73.0, "日圓", "FY3/2026", "決算短信", R26, "Verified")
f("dps.int27", "FY3/2027 中間股利 25 日圓（2026-12-09 起支付；期末未定）", 25.0, "日圓", "FY3/2027", "決算短信", RQ2, "Verified")
f("payout.fy26", "配息率", 0.336, "比率", "FY3/2026", "股利 ÷ 歸屬淨利", R26, "Verified")
f("sbc.res", "股票報酬準備金（株式報酬引当金）：FY3/2026 末 1,363、FY3/2025 末 1,415；現金流量表增減 −52（FY3/2026）、+961（FY3/2025）", 961, "百萬日圓", "FY3/2025", "股票薪酬未單獨揭露；準備金增減為近似，占營收 ≤0.08%", R26, "Verified")
cfd = {2022: (25726, 2218, 26797, 25271, 8), 2023: (28671, 2431, 33807, 47310, 4), 2024: (38364, 2676, 34909, 45998, 17240), 2025: (40216, 2618, 42436, 39918, 35000), 2026: (47204, 2355, 45821, 53738, 24758)}
for fy, (dep, gw, cx, dv, bb) in cfd.items():
    s = {2022: R22 + "；" + R23, 2023: R24, 2024: R24, 2025: R26, 2026: R26}[fy]
    f(f"dep.fy{fy}", "折舊費用（現金流量表）", dep, "百萬日圓", f"FY3/{fy}", "J-GAAP", s, "Verified")
    f(f"gw.fy{fy}", "商譽攤銷（現金流量表）", gw, "百萬日圓", f"FY3/{fy}", "J-GAAP", s, "Verified")
    f(f"capex.fy{fy}", "資本支出（有形＋無形固定資產取得之現金支出）", cx, "百萬日圓", f"FY3/{fy}", "現金流量表兩科目合計", s, "Verified")
    f(f"divp.fy{fy}", "支付股利", dv, "百萬日圓", f"FY3/{fy}", "現金流量表", s, "Verified")
    f(f"bb.fy{fy}", "庫藏股買回", bb, "百萬日圓", f"FY3/{fy}", "現金流量表", s, "Verified")
f("wc.fy2026", "營運資金變動（應收 −19,297、存貨 +1,433、應付 +2,298、合約負債 +1,930）", -13636, "百萬日圓", "FY3/2026", "現金流量表四科目合計（負＝流出）；只取得兩年", R26, "Verified")
f("wc.fy2025", "營運資金變動（應收 −6,311、存貨 +11,829、應付 −1,440、合約負債 −680）", 3398, "百萬日圓", "FY3/2025", "同上", R26, "Verified")
f("plan27.capex", "公司 FY3/2027 計畫：設備投資 53,000、折舊 50,000、廣告宣傳 78,000、人事費 103,000（百萬日圓）", 53000, "百萬日圓", "FY3/2027 公司計畫", "公司計畫（Interested-party）", HQ2, "Interested-party", IV)
# ---- 價格、貝它、共識 ----
f("beta.sa", "Beta（5 年；stockanalysis）", 0.14, "—", "2026-10-21", "5Y monthly", SA_ST + "（頁面日 2026-10-21）", "Verified")
f("beta.yf", "Beta（5 年月；Yahoo Finance 主要統計）", 0.13, "—", "2026-11-25", "5Y monthly", YF + "（擷取 2026-11-25）", "Verified")
for tk, nm, v, src in (("capcom", "Capcom", 0.485, CAPFACTS + "（兩來源 0.49、0.46 平均）"), ("nintendo", "任天堂", 0.21, CAPFACTS), ("konami", "Konami", 0.38, CAPFACTS), ("squareenix", "Square Enix", 0.33, CAPFACTS),
                       ("koeitecmo", "Koei Tecmo", 0.28, CAPFACTS), ("nexon", "Nexon", 0.57, CAPFACTS), ("ttwo", "Take-Two", 0.92, CAPFACTS)):
    f(f"peer.beta.{tk}", f"{nm} Beta（5 年；資料商）", v, "—", "2026-09～11", "資料商 5Y monthly", src, "Derived")
f("cons.tp", "賣方平均目標價（17 家；S&P Global 經 stockanalysis；頁面更新 2026-11-18，價格 2026-11-30；低 4,250、高 9,200）", 6730, "日圓", "2026-11-18", "平均", SA_FC, "Interested-party", IV_SV)
f("cons.rev27", "賣方營收共識 FY3/2027（1,480 十億日圓，與公司指引同；EPS 260.56）", 1480.0, "十億日圓", "FY3/2027", "平均", SA_FC, "Interested-party", IV_SV)
f("cons.eps27", "賣方 EPS 共識 FY3/2027", 260.56, "日圓", "FY3/2027", "平均", SA_FC, "Interested-party", IV_SV)
f("cons.rev28", "賣方營收與 EPS 共識 FY3/2028：頁面需付費而未取得", "未找到", "文字", "FY3/2028", "未取得", SA_FC, "Assumed")
# ---- Capcom 盈餘口徑交叉檢查用（來自 Capcom 個股模型事實總帳，不重讀原文）----
f("xc.capcom.ni.ttm", "Capcom 歸屬淨利 TTM（FY3/2026 54,587＋上半期 FY3/2027 43,083－上半期 FY3/2026 27,514）", 70156, "百萬日圓", "TTM 至 2026-09-30", "Capcom 事實總帳 ni.fy2026、ni.h127、ni.h126（Derived）", CAPFACTS, "Derived")
import glob as _g
_pfp = sorted(_g.glob(os.path.join(HERE, "..", "data", "px", "peer_fundamentals_*.csv")))[-1]
_pfn = os.path.basename(_pfp)
_capsh = float(next(r for r in csv.DictReader(open(_pfp, encoding="utf-8-sig")) if r["代號"] == "CAPCOM")["股數（百萬）"])
f("xc.capcom.sh", f"Capcom 流通股數（{_pfn}；{_capsh:g} 百萬股）", _capsh, "百萬股", "2026-09-30", "共用資料檔", f"software_ai/data/px/{_pfn}", "Verified")
# ---- AI 相關揭露 ----
f("ai.none", "說明資料（2026-11-10）與 FY3/2026 說明資料未見生成式 AI 的成本、人數、效率或營收數字；僅提及自家遊戲引擎 SOLAVES 用於開發", "未找到", "文字", "2025-05～2026-11", "公司揭露", PQ2 + "；" + BN + "20260513_Presentation_02.pdf", "Assumed")
f("ai.units", "AI 營收、AI 專案成本、AI 推論成本、因 AI 減少之人數、Digital 分部開發人員數、遊戲開發投資額（ゲームコンテンツ開発等に係る支出）：未找到（補足資料該欄為「−」）", "未找到", "文字", "—", "公司未揭露", HQ2, "Assumed")


def main():
    with open(os.path.join(HERE, "data", "facts_bandainamco.csv"), "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        for x in F:
            w.writerow([x["metric"], x["value"], x["unit"], x["period"], x["basis"], x["source"], x["date"], x["tag"], x["incentive"]])
    json.dump(F, open(os.path.join(HERE, "data", "facts_bandainamco.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    bad = [x["id"] for x in F if x["tag"] not in ("Verified", "Interested-party", "Analogy", "Assumed", "Derived") or (x["tag"] == "Interested-party" and not x["incentive"])]
    ids = [x["id"] for x in F]
    dup = {i for i in ids if ids.count(i) > 1}
    assert not bad and not dup, (bad, dup)
    val = {x["id"]: x["value"] for x in F}
    for fy in range(2022, 2027):
        s = sum(val[f"seg.{k}.fy{fy}"] for k, _ in SEG) + val[f"seg.adj.fy{fy}"]; t = val[f"rev.fy{fy}"]
        p = sum(val[f"segpf.{k}.fy{fy}"] for k, _ in SEG) + val[f"segpf.adj.fy{fy}"]; o = val[f"oi.fy{fy}"]
        print(f"FY3/{fy} 分部合計＋調整 {s} − 合併 {t} = {s - t}；分部利益合計 {p} − 營業利益 {o} = {p - o}")
    for tag in ("h126", "h127"):
        s = sum(val[f"seg.{k}.{tag}"] for k, _ in SEG) + val[f"seg.adj.{tag}"]; p = sum(val[f"segpf.{k}.{tag}"] for k, _ in SEG) + val[f"segpf.adj.{tag}"]
        print(f"{tag} 分部合計＋調整 − 合併營收 = {s - val['rev.' + tag]}；分部利益 − 營業利益 = {p - val['oi.' + tag]}")
    print(f"事實 {len(F)} 筆")


if __name__ == "__main__":
    main()
