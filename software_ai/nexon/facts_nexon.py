#!/usr/bin/env python3
"""Nexon（東證 3659）事實總帳：產生 data/facts_nexon.csv 與 data/facts_nexon.json（建置腳本讀 json）。
每列：id、指標、數值、單位、期間、口徑、出處、擷取日、標記。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
金額單位：百萬日圓（除非另註）。會計年度 12 月制：FY2025＝2025-01-01～2025-12-31；IFRS；合併。擷取日 2026-12-07。
重要限制：網路擷取經 WebFetch 摘要模型轉錄，PDF 原文未逐字人工核對；Nexon 的 2026 年第 3 季決算短信（含資產負債表附註的股數）原檔未取得，
資產負債表與季度數字取自公司 IR 的「決算說明資料」與「連結業績のお知らせ」（2026-11-10，IR 文件站 pdf.irpocket.com），股數為二路徑推定。
用法：python3 software_ai/nexon/facts_nexon.py
"""
import csv, json, os

HERE = os.path.dirname(os.path.abspath(__file__))
D = "2026-12-07"
IR = "https://pdf.irpocket.com/C3659/"
DECK = IR + "xoA3/DnNg/UwmY/Ypoh.pdf（Nexon 2026 年度第 3 四半期 決算說明資料，2026-11-10；p.32–39 季度表）"
REL = IR + "xoA3/DnNg/UwmY/kfYY.pdf（Nexon 2026 年度第 3 四半期連結業績のお知らせ，2026-11-10）"
H1T = IR + "xoA3/tx0r/q6NT/WJwA.pdf（Nexon 2026 年 12 月期 第 2 四半期（中間期）決算短信〔IFRS〕（連結），2026-08-13）"
YUHO = "https://disclosure2dl.edinet-fsa.go.jp/searchdocument/pdf/S100XSM4.pdf（Nexon 有價證券報告書 第 24 期＝FY2025，2026-03-24 提出；EDINET）"
Q4PR = IR + "YpwX/JXXC/xzjU.pdf（Nexon 2025 Q4 Prepared Remarks，2026-02-12）"
BW25 = "https://www.businesswire.com/news/home/20260212446839/en/Nexon-Releases-Earnings-for-Fourth-Quarter-and-Full-Year-2025（FY2025 決算新聞稿，2026-02-12）"
BW23 = "https://www.businesswire.com/news/home/20240208301535/en/Nexon-Releases-Earnings-for-Fourth-Quarter-and-Full-Year-2023（FY2023 決算新聞稿，2024-02-08）"
BWQ3 = "https://www.morningstar.com/news/business-wire/20261110389934/nexon-releases-earnings-for-third-quarter-2026（Q3 2026 決算新聞稿，2026-11-10）"
QTR = "https://quartr.com/events/nexon-co-ltd-3659-q3-2026_FGLjroJh（Q3 2026 摘要，二手）"
GB = "https://gamebusiness.jp/article/2026/11/10/28614.html（GameBusiness.jp 2026-11-10，二手）"
SA_ST = "https://stockanalysis.com/quote/tyo/3659/statistics/（頁面更新 2026-09-17）"
SA_FC = "https://stockanalysis.com/quote/tyo/3659/forecast/（頁面日 2026-10-06，Q3 決算前）"
SA_IS = "https://stockanalysis.com/quote/tyo/3659/financials/"
INV = "https://www.investing.com/equities/nexon-co-ltd（頁面日 2026-12-07）"
NDC = "https://en.sedaily.com/technology/2026/06/16/nexons-lee-jung-hun-ai-is-just-a-tool-creation-belongs-to（Nexon Developers Conference 2026，2026-06-16）"
CMB = "https://completeaitraining.com/news/nexon-says-ai-frees-developers-to-create-while-boasting-it/（資本市場說明會報導，2026-04-03；二手，原文未取得）"
IV = "公司自揭 KPI／指引／管理層說法：有呈現成長與可達成的誘因"
IV_SV = "賣方預估／目標價：賣方有維持客戶關係與評等立場的誘因；資料商轉載"

F = []


def f(i, metric, val, unit, period, basis, src, tag, inc=""):
    F.append(dict(id=i, metric=metric, value=val, unit=unit, period=period, basis=basis, source=src, date=D, tag=tag, incentive=inc))


IFRS = "IFRS 合併"
# ---- 年度合併損益（12 月制）----
for fy, v in zip(range(2021, 2026), (274462, 353714, 423356, 446211, 475102)):
    f(f"rev.fy{fy}", "營業收入（売上収益 revenue）", v, "百萬日圓", f"FY{fy}", IFRS, YUHO + "（主要經營指標五年表）", "Verified")
f("oi.fy2023", "營業利益（FY2023；新聞稿 ¥134.7 billion，百萬位未取得）", 134700, "百萬日圓", "FY2023", IFRS + "；新聞稿十億日圓位", BW23, "Verified")
f("oi.fy2024", "營業利益", 124176, "百萬日圓", "FY2024", IFRS, YUHO + "（連結損益計算書）", "Verified")
f("oi.fy2025", "營業利益", 124012, "百萬日圓", "FY2025", IFRS, YUHO + "（連結損益計算書）", "Verified")
for fy, v in ((2024, 164838), (2025, 193088)):
    f(f"cogs.fy{fy}", "營業成本（売上原価）", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in ((2024, 142176), (2025, 161928)):
    f(f"sga.fy{fy}", "銷管費（販売費及び一般管理費）", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in ((2024, 1039), (2025, 10673)):
    f(f"oinc.fy{fy}", "其他收益（その他の収益）", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in ((2024, 16060), (2025, 6747)):
    f(f"oexp.fy{fy}", "其他費用（その他の費用）", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in ((2024, 79698), (2025, 37250)):
    f(f"fin_i.fy{fy}", "金融收益", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in ((2024, 3400), (2025, 10513)):
    f(f"fin_c.fy{fy}", "金融費用", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in zip(range(2021, 2026), (135472, 140525, 125929, 195987, 140451)):
    f(f"pti.fy{fy}", "稅前利益", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in ((2024, 59771), (2025, 50752)):
    f(f"tax.fy{fy}", "法人所得稅費用", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in zip(range(2021, 2026), (114888, 100339, 70609, 134848, 92052)):
    f(f"ni.fy{fy}", "歸屬母公司淨利", v, "百萬日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in zip(range(2021, 2026), (128.91, 114.74, 82.89, 161.79, 114.48)):
    f(f"eps.fy{fy}", "基本每股盈餘", v, "日圓", f"FY{fy}", IFRS, YUHO, "Verified")
for fy, v in zip(range(2021, 2026), (6683, 7467, 8231, 9329, 9834)):
    f(f"emp.fy{fy}", "合併員工數（期末）", v, "人", f"FY{fy}（12-31）", "有價證券報告書 主要經營指標", YUHO, "Verified")
f("tax.stat", "法定有效稅率", 0.306, "比率", "FY2024、FY2025", "稅率調節表", YUHO, "Verified")
f("tax.act.fy24", "平均實際負擔稅率", 0.305, "比率", "FY2024", "稅率調節表", YUHO, "Verified")
f("tax.act.fy25", "平均實際負擔稅率", 0.361, "比率", "FY2025", "稅率調節表", YUHO, "Verified")
# 客戶所在地營收（有價證券報告書）與平台
REGN = {"jp": "日本", "kr": "韓國", "cn": "中國", "ne": "北美及歐洲", "ot": "其他"}
for fy, vals in ((2024, dict(jp=17768, kr=195022, cn=164116, ne=42522, ot=26783)), (2025, dict(jp=14014, kr=249973, cn=109513, ne=68582, ot=33020))):
    for k, v in vals.items():
        f(f"reg.{k}.fy{fy}", f"營業收入（依客戶所在地）：{REGN[k]}", v, "百萬日圓", f"FY{fy}", "有價證券報告書「依客戶所在地的營收」；與 IFRS 8 分部（依子公司所在地）口徑不同", YUHO, "Verified")
for fy, vals in ((2024, dict(pc=254042, mob=189687, oth=2482)), (2025, dict(pc=335313, mob=136245, oth=3544))):
    for k, v in vals.items():
        f(f"plat.{k}.fy{fy}", {"pc": "營業收入：PC 線上遊戲", "mob": "營業收入：手機遊戲", "oth": "營業收入：其他"}[k], v, "百萬日圓", f"FY{fy}", "有價證券報告書「依平台的營收」", YUHO, "Verified")
# IFRS 8 報告分部（FY2025；依子公司所在地）
for k, nm, v, p in (("jp", "日本", 5509, -4098), ("kr", "韓國", 400657, 132945), ("cn", "中國", 1774, -152), ("na", "北美", 28125, 712), ("ot", "其他（含歐洲）", 39037, -9463)):
    f(f"seg.{k}.fy2025", f"IFRS 8 報告分部營收：{nm}", v, "百萬日圓", "FY2025", "依子公司所在地；分部合計＝合併營收 475,102", YUHO, "Verified")
    f(f"segp.{k}.fy2025", f"IFRS 8 報告分部利益：{nm}", p, "百萬日圓", "FY2025", "分部損益", YUHO, "Verified")
f("top3.fy2025", "三大 IP（MapleStory、Dungeon&Fighter、FC）合計營收", 331500, "百萬日圓", "FY2025", "公司揭露（十億日圓位，與 FY2024 持平）；各 IP 絕對營收未揭露，只揭露年增率", BW25, "Verified")
f("othip.fy2025", "三大 IP 以外標題營收", 143600, "百萬日圓", "FY2025", "公司揭露（十億日圓位；年增 25%）", BW25, "Verified")
f("rd.fy2024", "研究開發費", 24944, "百萬日圓", "FY2024", "有價證券報告書", YUHO, "Verified")
f("rd.fy2025", "研究開發費", 26429, "百萬日圓", "FY2025", "有價證券報告書", YUHO, "Verified")
f("sbc.fy2024", "股票薪酬（權益交割型；現金流量表加回口徑）", 3220, "百萬日圓", "FY2024", "IFRS 2 權益交割費用；另有「株式報酬費用」合計 3,981", YUHO, "Verified")
f("sbc.fy2025", "股票薪酬（權益交割型；現金流量表加回口徑）", 4417, "百萬日圓", "FY2025", "IFRS 2 權益交割費用；另有「株式報酬費用」合計 5,767（營業成本 1,123、銷管費 3,227 為人事費中的股票薪酬）", YUHO, "Verified")
f("da.fy2024", "折舊攤銷（含使用權資產）", 10142, "百萬日圓", "FY2024", "現金流量表", YUHO, "Verified")
f("da.fy2025", "折舊攤銷（含使用權資產）", 11409, "百萬日圓", "FY2025", "現金流量表", YUHO, "Verified")
for fy, a, b in ((2024, 3639, 4047), (2025, 7934, 1560)):
    f(f"capex_ppe.fy{fy}", "取得有形固定資產支出", a, "百萬日圓", f"FY{fy}", "現金流量表", YUHO, "Verified")
    f(f"capex_int.fy{fy}", "取得無形資產支出", b, "百萬日圓", f"FY{fy}", "現金流量表", YUHO, "Verified")
for fy, a, b in ((2024, 10295, 54564), (2025, 24396, 96885)):
    f(f"divpaid.fy{fy}", "配息支付額", a, "百萬日圓", f"FY{fy}", "現金流量表", YUHO, "Verified")
    f(f"bbpaid.fy{fy}", "取得庫藏股支出", b, "百萬日圓", f"FY{fy}", "現金流量表", YUHO, "Verified")
for fy, v in zip(range(2021, 2026), (7.5, 10.0, 10.0, 22.5, 45.0)):
    f(f"dps.fy{fy}", "每股股利", v, "日圓", f"FY{fy}", "FY2025＝中間 15＋期末 30", YUHO, "Verified")
f("opt.n", "股票選擇權未行使數量（2025-12-31）", 12139893, "股", "2025-12-31", "加權平均履約價 2,227 日圓（可行使 10,685,361 股；表列 2,531 日圓，與總表不一致原因未查）；2026 年第 3 季因特別股利調整履約價，調整後數值未取得", YUHO, "Verified")
f("opt.k", "股票選擇權加權平均履約價（2025-12-31；特別股利調整前）", 2227, "日圓", "2025-12-31", "同上", YUHO, "Verified")
f("lease.fy25", "租賃負債（流動 20,830＋非流動 31,315）", 52145, "百萬日圓", "2025-12-31", IFRS, YUHO, "Verified")
f("cfo.fy2025", "營業現金流量（資料商）", 171872, "百萬日圓", "FY2025", "資料商彙總", SA_IS + "cash-flow-statement/（第二來源）", "Verified")
f("nwc.fy2025", "營運資金變動（資料商；加項為流入）", 64831, "百萬日圓", "FY2025", "資料商 Additional Metrics；FY2024 為 −62,309", SA_IS + "cash-flow-statement/", "Derived")
# ---- 季度（Q1 2025～Q3 2026；決算說明資料 p.32–39）----
QS = ["25Q1", "25Q2", "25Q3", "25Q4", "26Q1", "26Q2", "26Q3"]
QP = ["2025-01～03", "2025-04～06", "2025-07～09", "2025-10～12", "2026-01～03", "2026-04～06", "2026-07～09"]
QD = dict(
    kr=[54252, 71006, 69072, 55643, 57481, 61089, 80903], cn=[37580, 26871, 28377, 16685, 31393, 19355, 26357],
    jp=[3969, 2983, 3426, 3636, 3538, 2575, 2988], ne=[10856, 9457, 9452, 38817, 44465, 25536, 13319], ot=[7277, 8533, 8392, 8818, 15357, 12521, 14816],
    pc=[77596, 84482, 85191, 91588, 117566, 87498, 104391], mob=[36338, 34368, 33528, 32011, 34668, 33578, 33992],
    rev=[113934, 118850, 118719, 123599, 152234, 121076, 138383], oi=[41611, 37698, 37528, 7175, 58163, 31284, 41788],
    ni=[26272, 16758, 38165, 10857, 57225, 29639, 38133],
    c_roy=[10850, 15650, 13892, 14558, 14903, 11604, 18709], c_pers=[20072, 20872, 21041, 34119, 23367, 22432, 20777], c_oth=[8322, 10703, 10889, 12120, 11862, 14950, 13347],
    s_pers=[8360, 7373, 7771, 8462, 7808, 5559, 9546], s_pay=[7925, 10243, 9234, 18790, 13449, 11201, 11666], s_rd=[6707, 6457, 6967, 6298, 7152, 6756, 6631],
    s_adv=[5174, 5596, 8709, 16702, 8724, 10158, 9212], s_dep=[1059, 1148, 1135, 1175, 1380, 1390, 1514], s_oth=[3940, 4356, 4208, 4139, 4476, 4560, 5250],
    oinc=[250, 1452, 4107, 4864, 422, 1099, 479], oexp=[164, 206, 1452, 4925, 1372, 2281, 422], imp=[41, 198, 1299, 3021, 869, 1409, 8],
    fin_i=[6876, 9110, 25688, 16578, 19973, 11511, 12422], fin_c=[6642, 18257, 2718, 3898, 1218, 2345, 2942],
    pti=[38701, 28844, 54418, 18488, 75230, 40568, 50992], tax=[12378, 12961, 16696, 8717, 18856, 10636, 14087],
    mau=[12.9, 13.4, 13.3, 11.1, 10.9, 10.7, 11.2], pu=[2.4, 2.6, 2.6, 1.9, 2.0, 2.2, 2.4], prate=[18.6, 19.7, 19.9, 17.5, 18.4, 20.1, 21.0],
    arppu=[16137, 12472, 13705, 10732, 18692, 12486, 18269],
    fxkrw=[10.53, 10.34, 10.65, 10.65, 10.72, 10.63, 11.24], fxcny=[21.08, 20.04, 20.63, 21.78, 22.61, 23.34, 23.54], fxusd=[152.60, 144.59, 147.48, 154.15, 156.86, 159.49, 159.25],
    heads=[9501, 9556, 9786, 9834, 10023, 9888, 9894])
QN = dict(kr="營收（依客戶所在地）：韓國", cn="營收（依客戶所在地）：中國", jp="營收（依客戶所在地）：日本", ne="營收（依客戶所在地）：北美及歐洲", ot="營收（依客戶所在地）：其他地區",
          pc="營收（依平台）：PC／主機", mob="營收（依平台）：手機", rev="營業收入", oi="營業利益", ni="歸屬母公司本期利益",
          c_roy="營業成本：權利金（royalty）", c_pers="營業成本：人事費", c_oth="營業成本：其他", s_pers="銷管費：人事費", s_pay="銷管費：支付手續費（平台與支付通路）",
          s_rd="銷管費：研究開發費", s_adv="銷管費：廣告宣傳費", s_dep="銷管費：折舊攤銷", s_oth="銷管費：其他", oinc="其他收益", oexp="其他費用", imp="其他費用中的減損損失",
          fin_i="金融收益", fin_c="金融費用", pti="稅前利益", tax="法人所得稅費用", mau="主要 PC 與主機基本免費遊戲 MAU（定義與標題範圍未揭露）",
          pu="付費使用者數（同上）", prate="付費率（同上）", arppu="ARPPU（同上；單位期間未定義，日圓）", fxkrw="適用匯率：日圓／100 韓元", fxcny="適用匯率：日圓／人民幣",
          fxusd="適用匯率：日圓／美元", heads="合併員工數（期末；不含約聘）")
QU = dict(mau="百萬人", pu="百萬人", prate="%", arppu="日圓", fxkrw="日圓", fxcny="日圓", fxusd="日圓", heads="人")
for k, arr in QD.items():
    for q, p, v in zip(QS, QP, arr):
        tag = "Verified"
        basis = IFRS + "；成本明細未經會計師查核（說明資料註記）" if k.startswith(("c_", "s_")) else IFRS
        if k in ("mau", "pu", "prate", "arppu"): basis = "公司 KPI（定義未揭露，見 README）"
        f(f"q.{k}.{q}", QN[k], v, QU.get(k, "百萬日圓"), f"{q[2:]} {p}", basis, DECK, tag if k not in ("mau", "pu", "prate", "arppu") else "Interested-party", IV if k in ("mau", "pu", "prate", "arppu") else "")
# 9M 累計（公司揭露，作為加總核對）
for k, a, b in (("rev", 351503, 411693), ("oi", 116837, 131235), ("kr", 194330, 199473), ("cn", 92828, 77105), ("jp", 10378, 9101), ("ne", 29765, 83320), ("ot", 24202, 42694), ("pc", 247269, 309455), ("mob", 104234, 102238)):
    f(f"m9.{k}.25", "9M 累計（公司揭露）" + QN[k], a, "百萬日圓", "2025-01～09", IFRS, DECK, "Verified")
    f(f"m9.{k}.26", "9M 累計（公司揭露）" + QN[k], b, "百萬日圓", "2026-01～09", IFRS, DECK, "Verified")
f("m9.ni.26", "9M 累計歸屬母公司本期利益", 124997, "百萬日圓", "2026-01～09", IFRS, DECK + "；" + QTR, "Verified")
f("m9.eps.26", "9M 累計基本每股盈餘", 158.85, "日圓", "2026-01～09", IFRS, DECK, "Verified")
f("q3.eps.26", "Q3 2026 基本每股盈餘（Q3 本期利益 38,133 ÷ 48.84 日圓＝加權平均股數約 780.8 百萬股）", 48.84, "日圓", "2026Q3", IFRS, DECK, "Verified")
f("h1.eps.dil", "H1 2026 稀釋後每股盈餘 109.67（基本 109.96）", 109.67, "日圓", "2026 H1", IFRS, H1T, "Verified")
f("h1.eps.bas", "H1 2026 基本每股盈餘", 109.96, "日圓", "2026 H1", IFRS, H1T, "Verified")
# ---- 資產負債與現金流（2026-09-30；2025-12-31）----
BS = {"cash": (622358, 498868, "現金及約當現金"), "dep": (214417, 342239, "其他存款（その他の預金；流動）"), "ta": (1375120, 1410188, "資產合計"), "tl": (568915, 344270, "負債合計"),
      "cl": (459002, 223295, "流動負債合計"), "eq": (806205, 1065918, "權益合計"), "nci": (8170, 8374, "非控制權益"), "eqm": (69269, 63740, "權益法投資"),
      "ofa": (125270, 145883, "其他金融資產（非流動；組成未逐項揭露）"), "ts": (2583, 93820, "庫藏股（帳面）"), "re": (514699, 865211, "保留盈餘"),
      "gw": (46595, 49945, "商譽"), "ia": (47530, 36705, "無形資產"), "taxp": (26887, 46192, "應付所得稅"), "debt": (0, 0, "借款（無）")}
for k, (a, b, nm) in BS.items():
    f(f"bs.{k}.q326", nm + "（2026-09-30）", a, "百萬日圓", "2026-09-30", IFRS, DECK, "Verified")
    f(f"bs.{k}.fy25", nm + "（2025-12-31）", b, "百萬日圓", "2025-12-31", IFRS, DECK + "；" + YUHO, "Verified")
f("bs.lease.h1", "租賃負債（2026-06-30；流動 20,101＋非流動 29,247）", 49348, "百萬日圓", "2026-06-30", IFRS, H1T, "Verified")
f("bs.lease.q326", "租賃負債（2026-09-30；流動 7,606＋非流動 23,951）", 31557, "百萬日圓", "2026-09-30", IFRS, "Nexon 2026 年第 3 季決算短信（2026-11-10）資產負債表", "Verified")
f("bs.fvinv.h1", "其他公允價值投資（2026-06-30）：流動上市股票 19,648＋非流動股票 15,559＋非流動投資組合與其他 79,032", 114239, "百萬日圓", "2026-06-30", IFRS, "Nexon 2026 年上半期報告書附註 6（第 26–28 頁）", "Verified")
f("rsu.n", "無償新股預約權（2026-04-10 授與，零履約價）", 2754092, "股", "2026-04-10", "公司公告", "Nexon 2026 年上半期報告書第 8–9 頁", "Verified")
f("bs.lease.note", "租賃負債 2026-09-30：決算說明資料與連結業績文件未列；沿用 2026-06-30 值", "未找到", "文字", "2026-09-30", "—", DECK, "Assumed")
f("cf.cfo.9m26", "營業現金流量 9M 2026（2025 同期 123,021）", 60519, "百萬日圓", "2026-01～09", IFRS, DECK, "Verified")
f("cf.cfi.9m26", "投資現金流量 9M 2026（2025 同期 172,765）", 153714, "百萬日圓", "2026-01～09", IFRS, DECK, "Verified")
f("cf.cff.9m26", "籌資現金流量 9M 2026（2025 同期 −94,876）", -81733, "百萬日圓", "2026-01～09", IFRS, DECK, "Verified")
f("div.special", "特別股利 415 日圓／股，付給外部股東 3,237 億日圓（415 × 流通股，不含合併信託）；基準日 2026-09-30、支付 2026-11-25（已宣告、2026-09-30 資產負債表日尚未支付，現金內含）", 323740, "百萬日圓", "2026-11-25 支付", "415 日圓 × 780,096,801 股", "Nexon 2026 年第 3 季決算短信（2026-11-10）", "Verified")
f("div.special.ps", "特別股利每股", 415, "日圓", "2026-11-25 支付", "H1 決算短信預告 FY2026 期末配息 415（特別配当）＋30", H1T + "；" + REL, "Verified")
f("div.ord", "FY2026 普通股利：中間 30（已付）＋期末 30＝年 60；股東回饋政策：前一年度營業利益的 33% 以上；ROE 中長期目標 15%", 60, "日圓", "FY2026", "公司公告（Interested-party）", REL + "；" + DECK, "Interested-party", IV)
f("sh.h1.iss", "發行股數（2026-06-30，含庫藏）", 793516908, "股", "2026-06-30", "H1 決算短信封面", H1T, "Verified")
f("sh.h1.trs", "庫藏股數（2026-06-30；其中 1,216,510 股為合併子公司持有）", 9173910, "股", "2026-06-30", "H1 決算短信封面", H1T, "Verified")
f("sh.cancel", "庫藏股註銷 13,238,900 股（2026-08-31）", 13238900, "股", "2026-08-31", "H1 決算短信「重要後續事項」", H1T, "Verified")
f("sh.out.div", "期末流通股數＝已發行 781,311,311 − 自己株式 1,214,510", 780.096801, "百萬股", "2026-09-30", "Nexon 2026 年第 3 季決算短信（2026-11-10）封面", "Nexon 2026 年第 3 季決算短信（2026-11-10）", "Verified")
f("sh.out.eps", "路徑二：Q3 加權平均股數＝Q3 本期利益 38,133 ÷ 基本 EPS 48.84", 780.8, "百萬股", "2026Q3", "Derived", DECK, "Derived")
f("sh.out.inv", "路徑三（資料商，第二來源）：investing.com 流通股數", 780.1, "百萬股", "2026-12-07", "資料商", INV, "Derived")
f("sh.ref784", "共用同業檔沿用的 Nexon 股數（stockanalysis，2026-09-17）；為 2026-06-30 的舊值（註銷與買回前）", 784.38, "百萬股", "2026-06-30", "資料商", SA_ST, "Derived")
# ---- 指引、共識、價格、beta ----
f("g.q4.rev", "Q4 2026 公司指引：營收 107,725～118,889；營業利益 4,010～11,709；本期利益 4,656～10,624（百萬日圓）", 113307, "百萬日圓", "2026Q4", "指引區間中點（營收）", DECK + "；" + BWQ3, "Interested-party", IV)
f("g.fy.rev", "FY2026 公司指引：營收 519,417～530,582；營業利益 135,245～142,944；歸屬本期利益 129,653～135,621（百萬日圓；2026-11-10 公布，首次提供全年區間）", 525000, "百萬日圓", "FY2026", "指引區間中點（營收）", QTR + "；" + BWQ3, "Interested-party", IV)
f("g.fy.oi", "FY2026 公司指引營業利益中點", 139095, "百萬日圓", "FY2026", "指引區間中點", QTR, "Interested-party", IV)
f("g.fy.ni", "FY2026 公司指引歸屬本期利益中點", 132637, "百萬日圓", "FY2026", "指引區間中點", QTR, "Interested-party", IV)
f("g.fx", "公司指引採用匯率：US$1＝¥160.7（FY 發布）；Q4 假設 USD 157.98、100 韓元 11.81 日圓、人民幣 23.54 日圓；Q4 敏感度：美元兌日圓每 1 日圓，營收 ±0.71 十億日圓、營業利益 ±0.07 十億日圓", 157.98, "日圓/US$", "2026Q4", "公司假設（Interested-party）", DECK, "Interested-party", IV)
f("cons.tp", "賣方平均目標價（19 家；2026-10-06；Q3 決算前）", 2971, "日圓", "2026-10-06", "平均；中位 3,000、低 2,270、高 3,600", SA_FC, "Interested-party", IV_SV)
f("cons.rev26", "賣方營收共識 FY2026（2026-10-06；Q3 決算前）", 511.91, "十億日圓", "FY2026", "平均；範圍 490.1～537.0", SA_FC, "Interested-party", IV_SV)
f("cons.eps26", "賣方 EPS 共識 FY2026（2026-10-06；Q3 決算前）", 141.75, "日圓", "FY2026", "平均；範圍 102.53～185.00", SA_FC, "Interested-party", IV_SV)
f("beta.sa", "Beta（5 年；資料商）", 0.55, "—", "2026-09-17", "5Y", SA_ST, "Verified")
f("beta.inv", "Beta（investing.com；第二來源）", 0.65, "—", "2026-12-07", "資料商（期間未標）", INV, "Verified")
f("ttm.rev", "TTM 營收（2026-09-30）：資料商 535,292；本檔季度加總 123,599＋152,234＋121,076＋138,383＝535,292", 535292, "百萬日圓", "2026-09-30", "Derived；與 investing.com 頁面 535.29B 一致", SA_IS + "；" + INV, "Derived")
# ---- AI 相關揭露 ----
for i, m, b, s in (
    ("ai.q3", "2026 年第 3 季決算說明資料 p.4：『クリエイティブに関する意思決定は人を中心に行いつつ、AIの活用を加速』；無金額、無用量、無預算", "質性", DECK),
    ("ai.ndc", "Nexon Developers Conference 2026（2026-06-16）：日本子公司執行長稱 AI 為『excellent tool』、『lowers the cost of generating and analyzing information and content to near zero』；韓國共同執行長提出『context capital』（累積的營運知識、使用者關係與社群文化）為 AI 時代競爭力；無生產力、人數或成本的量化數字", "質性", NDC),
    ("ai.cmb", "資本市場說明會報導（2026-04-03；二手）：執行長稱『doesn't replace creative people, it frees them to create, with context』；Embark Studios 負責人稱 ARC Raiders 與 THE FINALS 以『significantly fewer people』、『a fraction of the cost』的 AAA 成本做成並歸功 AI；ARC Raiders 的 AI 生成 NPC 配音已換成真人演員；無量化數字", "質性", CMB),
    ("ai.units", "AI 營收、AI 專案成本、AI 推論成本、因 AI 減少之人數、開發人員數、資本化開發成本：未找到（公司未揭露；決算說明資料註記『資本化開發成本未揭露』、『開發人員數未單獨揭露』）", "未找到", DECK)):
    f(i, m, b, "文字", "2026", "公司揭露／管理層說法", s, "Interested-party" if b == "質性" else "Assumed", IV if b == "質性" else "")
f("proj", "2026 年第 3 季：停止 6 個專案、人員與資金重點配置；新作 TEMPPAL: OVERGEARED 與 Azur Promilia 2026-11-26 上市；Arad: Idle RPG 延至 2027 上半；ARC Raiders 累計逾 1,700 萬本；DAVE THE DIVER 逾 1,000 萬本", "質性", "文字", "2026Q3", "公司揭露", DECK + "；" + GB, "Interested-party", IV)
f("ip.q3", "Q3 2026 IP 年增（營收，公司揭露只有百分比）：MapleStory 合計 +72%（韓國 +19%、Global 約 2 倍）、Dungeon&Fighter −33%、FC 兩位數成長；三大 IP 合計 108.5 十億日圓（+24%）、其他標題 29.9（−4%）", "質性", "文字", "2026Q3", "公司揭露（絕對值未揭露）", BWQ3 + "；" + DECK, "Interested-party", IV)
f("ip.fy25", "FY2025 IP 年增：MapleStory +43%、Dungeon&Fighter −21%、FC 約持平；三大 IP 331.5 十億日圓（持平）、其他標題 143.6（+25%）；ARC Raiders 2026-02 累計逾 1,400 萬本；Q4 2025 ARC Raiders 遞延 27.7 十億日圓營收（多數在 2026 Q1 認列）", "質性", "文字", "FY2025", "公司揭露", BW25 + "；" + Q4PR, "Interested-party", IV)


def main():
    with open(os.path.join(HERE, "data", "facts_nexon.csv"), "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        for x in F:
            w.writerow([x["metric"], x["value"], x["unit"], x["period"], x["basis"], x["source"], x["date"], x["tag"], x["incentive"]])
    json.dump(F, open(os.path.join(HERE, "data", "facts_nexon.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    bad = [x["id"] for x in F if x["tag"] not in ("Verified", "Interested-party", "Analogy", "Assumed", "Derived") or (x["tag"] == "Interested-party" and not x["incentive"])]
    ids = [x["id"] for x in F]
    dup = {i for i in ids if ids.count(i) > 1}
    assert not bad and not dup, (bad, dup)
    v = {x["id"]: x["value"] for x in F}
    for i, q in enumerate(QS):
        s = sum(v[f"q.{k}.{q}"] for k in ("kr", "cn", "jp", "ne", "ot")); p = v[f"q.pc.{q}"] + v[f"q.mob.{q}"]
        oi = v[f"q.rev.{q}"] - sum(v[f"q.{k}.{q}"] for k in ("c_roy", "c_pers", "c_oth", "s_pers", "s_pay", "s_rd", "s_adv", "s_dep", "s_oth")) + v[f"q.oinc.{q}"] - v[f"q.oexp.{q}"]
        print(q, "地區合計−合併", s - v[f"q.rev.{q}"], "平台合計−合併", p - v[f"q.rev.{q}"], "成本重算營業利益−公布", oi - v[f"q.oi.{q}"])
    for fy in (2024, 2025):
        print(fy, "地區合計−合併", sum(v[f"reg.{k}.fy{fy}"] for k in REGN) - v[f"rev.fy{fy}"])
    for k in ("rev", "oi", "kr", "cn", "jp", "ne", "ot", "pc", "mob"):
        print("9M", k, sum(v[f"q.{k}.{q}"] for q in QS[4:]) - v[f"m9.{k}.26"], sum(v[f"q.{k}.{q}"] for q in QS[:3]) - v[f"m9.{k}.25"])
    print(f"事實 {len(F)} 筆")


if __name__ == "__main__":
    main()
