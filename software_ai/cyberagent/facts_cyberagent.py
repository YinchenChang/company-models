#!/usr/bin/env python3
"""CyberAgent（4751）事實總帳：產生 data/facts_cyberagent.csv。build_cyberagent.py 由此檔取數（單一事實來源）。
用法：python3 software_ai/cyberagent/facts_cyberagent.py   （寫出 data/facts_cyberagent.csv）
欄位：指標,數值,單位,期間,口徑,出處,擷取日,標記,來源誘因
標記規則（2026-11-30 獨立核對修正）：分部營收與營業利益取自二次來源者（FY2024 營業利益、FY2026 全年、九個月累計、上半年）一律標 Derived，直到回有價證券報告書或決算短信分部頁核對；法定申報或公司 IR 頁（含其 XBRL 轉載）＝Verified；公司自揭 KPI、指引、賣方＝Interested-party（必填來源誘因）；
         兩個以上二次來源（媒體、第三方簡報轉載）互相一致者＝Verified 並於出處寫「二次來源」；由原文相加相除或由 YoY 回推＝Derived。
擷取日：2026-11-29（本版）。找不到的項目不入此檔，列在 research 第 9 節。
"""
import csv
import os

HERE = os.path.dirname(os.path.abspath(__file__))
D = "2026-11-29"
MJ = "百萬日圓"
BN = "十億日圓"

U_TAN = "https://www2.jpx.co.jp/disc/47510/081220261111572869_tse-acedjpsm-47510-20261111347510-ixbrl.htm 決算短信 2026年9月期 サマリー（2026-11-11；WebFetch 轉錄）"
U_IPL = "https://irbank.net/E05072/081220261111572869/pl 決算短信 2026年9月期 連結損益計算書（XBRL 轉載；二次來源）"
U_ICF = "https://irbank.net/E05072/081220261111572869/cf 決算短信 2026年9月期 連結キャッシュ・フロー計算書（XBRL 轉載；二次來源）"
U_IBS = "https://irbank.net/E05072/081220261111572869/bs 決算短信 2026年9月期 連結貸借対照表（XBRL 轉載；二次來源）"
U_Y25 = "https://disclosure2dl.edinet-fsa.go.jp/searchdocument/pdf/S100XCU9.pdf 有價證券報告書 FY2025（2025 年 12 月提出）"
U_T5 = "https://www.cyberagent.co.jp/en/ir/library/trend5year/ 公司 IR 頁 5-Year Results（FY2022–FY2026）"
U_DK = "https://2slides.com/ja/gallery/cyberagent-fy2026-earnings-presentation FY2026 決算說明資料第三方轉載（二次來源，未回公司原檔核對）"
U_GB25 = "https://gamebiz.jp/news/416048 gamebiz 2025-11-14 FY2025 決算報導（二次來源）"
U_GB3Q = "https://gamebiz.jp/news/430770 gamebiz 2026-08-07 FY2026 Q3 決算報導（二次來源）"
U_GB2Q = "https://gamebiz.jp/news/425822 gamebiz 2026-05-13 FY2026 H1 決算報導（二次來源）"
U_GBU = "https://www.gamebusiness.jp/article/2026/11/12/28657.html GameBusiness 2026-11-12 FY2026 決算報導（二次來源）"
U_ADV = "https://www.advertimes.com/?p=563770 Advertimes 2026-11-12 FY2026 決算報導（二次來源）"
U_QTR = "https://quartr.com/events/cyberagent-inc-4751-q4-2026_FYbwbyuj Quartr FY2026 Q4 摘要（二次來源）"
U_TD = "TDnet 決算短信 2026年9月期 原檔 PDF（2026-11-11）；2026-12-24 讀取"
U_Y26 = "有價證券報告書 FY2026（第 29 期，2026-12-18 提出，EDINET E05072）原檔 PDF；2026-12-24 讀取"
U_SA = "https://stockanalysis.com/quote/tyo/4751/financials/（資料商，第二來源）"
U_MS = "https://uk.marketscreener.com/quote/stock/CYBERAGENT-INC-6814805/quotes/ MarketScreener 日線收盤（2026-11-27 15:30 JST 後；延遲報價）"

R = []  # (指標, 數值, 單位, 期間, 口徑, 出處, 標記, 誘因)


def add(m, v, u, per, basis, src, tag, inc=""):
    R.append((m, v, u, per, basis, src, tag, inc))


FY = {"FY2022": "FY2022（2021-10～2022-09）", "FY2023": "FY2023（2022-10～2023-09）", "FY2024": "FY2024（2023-10～2024-09）",
      "FY2025": "FY2025（2024-10～2025-09）", "FY2026": "FY2026（2025-10～2026-09）"}
JG = "日本會計準則（J-GAAP）連結"

# ---- 合併損益 ----
for y, rev, oi in (("FY2022", 709923, 67552), ("FY2023", 719451, 22351), ("FY2024", 801236, 40083), ("FY2025", 874030, 71702), ("FY2026", 970618, 77249)):
    add("合併營收", rev, MJ, FY[y], JG + "；FY2023 起為重編後值", U_T5, "Verified")
    add("合併營業利益", oi, MJ, FY[y], JG, U_T5, "Verified")
for y, v, src in (("FY2024", 582472, U_Y25 + " p.61"), ("FY2025", 609978, U_Y25 + " p.61"), ("FY2026", 677952, U_IPL)):
    add("營業成本", v, MJ, FY[y], JG, src, "Verified")
for y, v, src in (("FY2024", 178680, U_Y25 + " p.61"), ("FY2025", 192349, U_Y25 + " p.61"), ("FY2026", 215416, U_IPL)):
    add("販管費", v, MJ, FY[y], JG, src, "Verified")
for y, a, b, src in (("FY2024", 1753, 2121, U_Y25 + " p.61"), ("FY2025", 1622, 1581, U_Y25 + " p.61"), ("FY2026", 2697, 1062, U_IPL)):
    add("營業外收益", a, MJ, FY[y], JG, src, "Verified")
    add("營業外費用", b, MJ, FY[y], JG, src, "Verified")
for y, a, b, src in (("FY2024", 313, 8815, U_Y25 + " p.61"), ("FY2025", 2319, 7835, U_Y25 + " p.61"), ("FY2026", 1624, 3909, U_IPL)):
    add("特別利益", a, MJ, FY[y], JG, src, "Verified")
    add("特別損失", b, MJ, FY[y], JG, src, "Verified")
for y, pbt, tax, nci, nio, src in (("FY2024", 31213, 10837, 4398, 15977, U_Y25 + " p.61"), ("FY2025", 66227, 24263, 10296, 31667, U_Y25 + " p.61 與 " + U_IPL),
                                   ("FY2026", 76599, 22022, 11575, 43001, U_IPL)):
    add("稅前利益", pbt, MJ, FY[y], JG, src, "Verified")
    add("所得稅", tax, MJ, FY[y], JG, src, "Verified")
    add("非控制權益淨利", nci, MJ, FY[y], JG, src, "Verified")
    add("歸屬母公司淨利", nio, MJ, FY[y], JG, src, "Verified")
# ---- 子公司 Cygames（少數股權主要在這裡；2026-12-24 補）----
_CY = "https://disclosure2dl.edinet-fsa.go.jp/searchdocument/pdf/S100XCU9.pdf 有價證券報告書 FY2025「関係会社の状況」（2026-12-24 讀取）"
add("Cygames：母公司表決權比例", 64.5, "%", "2025-09-30", JG, _CY, "Verified")
add("Cygames：淨資產", 219861, MJ, "2025-09-30", JG + "；單體", _CY, "Verified")
add("Cygames：總資產", 258991, MJ, "2025-09-30", JG + "；單體", _CY, "Verified")
add("Cygames：淨利", 21782, MJ, FY["FY2025"], JG + "；單體", _CY, "Verified")
add("經常利益", 78884, MJ, FY["FY2026"], JG, U_TAN, "Verified")
add("基本 EPS", 31.56, "日圓", FY["FY2024"], JG, U_SA + "income-statement", "Verified")
add("基本 EPS", 62.52, "日圓", FY["FY2025"], JG, U_TAN, "Verified")
add("基本 EPS", 84.81, "日圓", FY["FY2026"], JG, U_TAN, "Verified")
add("稀釋 EPS", 80.02, "日圓", FY["FY2026"], JG, U_TAN, "Verified")
add("稀釋 EPS", 58.96, "日圓", FY["FY2025"], JG, U_TAN, "Verified")
add("毛利（合併）", 292665, MJ, FY["FY2026"], JG, U_IPL, "Verified")

# ---- 分部（FY2025 取有價證券報告書 p.95；FY2024 由 FY2025 YoY 回推；FY2026 取二次來源）----
SEGN = ["Media&IP", "インターネット広告", "ゲーム", "投資育成"]
y25 = U_Y25 + " p.95 報告セグメント"
for nm, s, o in (("Media&IP", 231543, 7291), ("インターネット広告", 461220, 17602), ("ゲーム", 216710, 60063), ("投資育成", 1663, -1515)):
    add(f"分部營收｜{nm}", s, MJ, FY["FY2025"], "含分部間營收；公司 FY2025 重編後口徑", y25, "Verified")
    add(f"分部營業利益｜{nm}", o, MJ, FY["FY2025"], "公司分部利益", y25, "Verified")
add("分部間消除（セグメント間取引）", -37107, MJ, FY["FY2025"], "合併營收＝分部營收合計＋此列（原表合計 911,138 與四分部加總 911,136 差 2：公司原表四捨五入）", y25, "Verified")
add("全社費用等（分部利益調整額）", -11740, MJ, FY["FY2025"], "調整額，主要為未分攤一般管理費", y25, "Verified")
# FY2024：YoY 回推
add("分部營收｜Media&IP", 200120, MJ, FY["FY2024"], "含分部間營收；由 FY2025 231,543 ÷ (1+15.7%) 回推（公司 FY2025 重編後比較值；±0.1%）", U_GB25 + "；" + y25, "Derived")
add("分部營收｜インターネット広告", 434600, MJ, FY["FY2024"], "含分部間營收；第三方簡報轉載 4,346 億（FY2025 重編後比較值；億圓單位）；與 461,220÷1.061＝434,702 相符", U_DK, "Derived")
add("分部營收｜ゲーム", 195985, MJ, FY["FY2024"], "含分部間營收；FY2024 決算報導 1,959.85 億；與 216,710÷1.106＝195,937 相符", "https://gamebiz.jp/news/395015 gamebiz 2024-10-30 FY2024 決算報導（二次來源）", "Derived")
add("分部營收｜投資育成", 6342, MJ, FY["FY2024"], "含分部間營收；FY2024 決算報導 63.42 億；與 1,663÷(1−73.8%)＝6,347 相符", "https://gamebiz.jp/news/395015 gamebiz 2024-10-30（二次來源）", "Derived")
add("分部營業利益｜Media&IP", -755, MJ, FY["FY2024"], "FY2025 決算報導所載前期值（重編後）", U_GB25, "Derived")
add("分部營業利益｜インターネット広告", 20467, MJ, FY["FY2024"], "由 FY2025 17,602 ÷ (1−14.0%) 回推", U_GB25, "Derived")
add("分部營業利益｜ゲーム", 30569, MJ, FY["FY2024"], "FY2024 決算報導 305.69 億；FY2025 60,063＝+96.5% 相符", "https://gamebiz.jp/news/395015（二次來源）；" + U_GB25, "Derived")
add("分部營業利益｜投資育成", 426, MJ, FY["FY2024"], "FY2024 決算報導 4.26 億；FY2025 −1,515 之前期值相符", "https://gamebiz.jp/news/395015（二次來源）", "Derived")
# FY2026：決算短信原檔的報告分部表（百萬日圓；2026-12-24 起取代二次來源的億圓值）
d26 = U_TD + " 報告分部表"
add("分部營收｜Media&IP", 250045, MJ, FY["FY2026"], "含分部間營收（外部 232,290）", d26, "Verified")
add("分部營收｜インターネット広告", 487680, MJ, FY["FY2026"], "含分部間營收（外部 461,027）", d26, "Verified")
add("分部營收｜ゲーム", 277365, MJ, FY["FY2026"], "含分部間營收（外部 276,942）", d26, "Verified")
add("分部營收｜投資育成", 358, MJ, FY["FY2026"], "含分部間營收（全為外部）；年減 78.5%", d26, "Verified")
add("分部營業利益｜Media&IP", 14804, MJ, FY["FY2026"], "公司分部利益", d26, "Verified")
add("分部營業利益｜インターネット広告", 18521, MJ, FY["FY2026"], "公司分部利益", d26, "Verified")
add("分部營業利益｜ゲーム", 60021, MJ, FY["FY2026"], "公司分部利益", d26, "Verified")
add("分部營業利益｜投資育成", -2007, MJ, FY["FY2026"], "公司分部利益", d26, "Verified")
add("全社費用等（分部利益調整額）", -14090, MJ, FY["FY2026"], "調整額，主要為未分攤一般管理費；與投資育成合計 −16,097", d26, "Verified")
add("分部間消除（セグメント間取引）", -44830, MJ, FY["FY2026"], "四分部合計 1,015,449（原表四捨五入）", d26, "Verified")
# 近期累計（九個月、上半年）
for nm, s9, o9, sh, oh in (("Media&IP", 183931, 13178, 124812, 10396), ("インターネット広告", 363687, 15425, 242349, 11275), ("ゲーム", 193391, 50923, 132227, 38596), ("投資育成", 243, -1648, 235, -764)):
    add(f"分部營收｜{nm}", s9, MJ, "FY2026 九個月累計（2025-10～2026-06）", "含分部間營收", U_GB3Q, "Derived")
    add(f"分部營業利益｜{nm}", o9, MJ, "FY2026 九個月累計（2025-10～2026-06）", "公司分部利益", U_GB3Q, "Derived")
    add(f"分部營收｜{nm}", sh, MJ, "FY2026 上半年（2025-10～2026-03）", "含分部間營收", U_GB2Q, "Derived")
    add(f"分部營業利益｜{nm}", oh, MJ, "FY2026 上半年（2025-10～2026-03）", "公司分部利益", U_GB2Q, "Derived")
add("合併營收", 709272, MJ, "FY2026 九個月累計", JG, U_GB3Q, "Verified")
add("合併營業利益", 67449, MJ, "FY2026 九個月累計", JG, U_GB3Q, "Verified")
add("合併營收", 478584, MJ, "FY2026 上半年", JG, U_GB2Q, "Verified")
add("合併營業利益", 52459, MJ, "FY2026 上半年", JG, U_GB2Q, "Verified")
add("合併營收（單季）", 261300, MJ, "FY2026 Q4（2026-07～09）", "FY 合併減九個月累計 261,346；Quartr 報 261.3 十億", U_QTR, "Verified")
add("合併營業利益（單季）", 9800, MJ, "FY2026 Q4（2026-07～09）", "FY 合併減九個月累計＝9,800（−57.2% YoY）；年末特別獎勵 3.2 十億日圓列入販管費", U_QTR + "；" + U_DK, "Verified")
add("遊戲 Q4 單季營收", 83974, MJ, "FY2026 Q4", "遊戲 FY 277,365 減九個月 193,391", "Derived：FY2026 與九個月累計相減", "Derived")
# ---- 現金流與資產負債 ----
for y, da, ppe, ita, ocf, src in (("FY2024", 10436, 6679, 14237, 53231, U_Y25 + " p.65"), ("FY2025", 9115, 10717, 17060, 79518, U_Y25 + " p.65"), ("FY2026", 14182, 11926, 18541, 64676, U_ICF)):
    add("折舊攤銷（CF 表）", da, MJ, FY[y], JG, src, "Verified")
    add("有形固定資產取得支出", ppe, MJ, FY[y], JG, src, "Verified")
    add("無形固定資產取得支出", ita, MJ, FY[y], JG, src, "Verified")
    add("營業現金流", ocf, MJ, FY[y], JG, src, "Verified")
for y, v in (("FY2022", -14784), ("FY2023", 2691), ("FY2024", 12932), ("FY2025", 14108)):
    add("營運資金變動（正＝現金流入）", v, MJ, FY[y], "資料商標準化；正值＝營運資金減少（現金流入）", U_SA + "cash-flow-statement", "Verified")
add("應收增減（CF 表，負＝增加）", -11567, MJ, FY["FY2026"], JG, U_ICF, "Verified")
add("應付增減（CF 表）", 18988, MJ, FY["FY2026"], JG, U_ICF, "Verified")
add("現金及預金", 234222, MJ, "2026-09-30", JG, U_IBS, "Verified")
add("短期借入金", 1815, MJ, "2026-09-30", JG, U_IBS, "Verified")
add("長期借入金", 54472, MJ, "2026-09-30", JG, U_IBS, "Verified")
add("一年內到期長期借入金", 2110, MJ, "2026-09-30", JG + "；借入金等明細表合計 58,398（短期 1,815＋2,110＋54,472）", U_Y26 + " p.103", "Verified")
add("轉換公司債（2029 年到期，面額）", 39950, MJ, "2026-09-30", JG + "；償還預定額（發行 40,000，已轉換 50）", U_Y26 + " p.83、p.103", "Verified")
add("期末股利總額（FY2026）", 10142, MJ, "2026-09-30 基準日", "每股 20 日圓；2026-12-18 股東常會決議，2026-12-21 起發放", U_TD + "；" + U_Y26 + " p.42", "Verified")
add("轉換公司債（2029 年到期，帳面）", 40217, MJ, "2026-09-30", JG + "；面額 40,000；FY2025 帳面 40,353", U_IBS, "Verified")
add("非控制權益（帳面）", 86770, MJ, "2026-09-30", JG, U_IBS, "Verified")
add("新株予約權（帳面）", 3041, MJ, "2026-09-30", JG, U_IBS, "Verified")
add("投資有價證券", 45602, MJ, "2026-09-30", JG + "；帳面", U_IBS, "Verified")
add("投資有價證券：有市價之關係會社株式（帳面）", 1910, MJ, "2026-09-30", "市價 7,871，差額 5,960", U_Y26 + " p.82", "Verified")
add("投資有價證券：其他有價證券（市價）", 31955, MJ, "2026-09-30", "已按市價列帳（第 1 層級）", U_Y26 + " p.82–83", "Verified")
add("股票選擇權費用", 451, MJ, FY["FY2026"], "營業成本 6＋販管費 445；另有限制股票報酬 22（販管費）", U_Y26 + " p.86 股票選擇權附註、p.93 限制股票附註", "Verified")
add("股票選擇權費用", 534, MJ, FY["FY2025"], "營業成本 8＋販管費 526", U_Y26 + " 同上", "Verified")
add("現金及預金", 229849, MJ, "2025-09-30", JG, U_Y25 + " p.59", "Verified")
add("非控制權益（帳面）", 91927, MJ, "2025-09-30", JG, U_Y25 + " p.60", "Verified")
add("純資產", 300063, MJ, "2026-09-30", JG, U_TAN, "Verified")
add("自己資本", 210251, MJ, "2026-09-30", JG, U_TAN, "Verified")
add("淨現金（公司定義）", 135600, MJ, "2026-09-30", "公司簡報揭露（定義未取得）；Interested-party", U_DK, "Interested-party", "公司自訂口徑，管理層向市場說明財務體質")
add("轉換公司債轉換價格（發行時）", 1507, "日圓", "2022-11-17 發行", "2029 年到期歐元日圓計價附取得條項（交付股數上限型）轉換公司債；發行總額 40,000；全額轉換 26,542,800 股", U_Y25 + " p.99–100", "Verified")
add("稀釋股數增加（FY2025 平均）：轉換公司債", 26542800, "股", FY["FY2025"], "每股稀釋盈餘計算", U_Y25 + " p.99", "Verified")
add("稀釋股數增加（FY2025 平均）：新株予約權", 2676606, "股", FY["FY2025"], "庫藏股法（FY2025 平均股價）", U_Y25 + " p.99", "Verified")
add("稀釋股數增加（FY2026 平均）：轉換公司債", 26509622, "股", FY["FY2026"], "每股稀釋盈餘計算；＝39,950 百萬日圓 ÷ 1,507", U_TD + "；" + U_Y26 + " p.101", "Verified")
add("稀釋股數增加（FY2026 平均）：新株予約權", 2643612, "股", FY["FY2026"], "庫藏股法（FY2026 平均股價）", U_TD + "；" + U_Y26 + " p.101", "Verified")
add("新株予約權標的股數（2025-09-30 未行使合計）", 2844300, "股", "2025-09-30", "5 批合計 8,000＋406,400＋758,400＋984,300＋687,200", U_Y25 + " p.30–36", "Derived")
add("發行股數（含庫藏）", 507133370, "股", "2026-09-30", "決算短信封面", U_TAN, "Verified")
add("庫藏股數", 1108, "股", "2026-09-30", "決算短信封面", U_TAN, "Verified")
add("營業租賃未來最低付款", 25674, MJ, "2025-09-30", "借方；不計入淨債務", U_Y25 + " p.76", "Verified")
add("營業租賃未來最低付款", 35109, MJ, "2026-09-30", "借方；一年內 6,750、一年以上 28,358；不計入淨債務", U_Y26 + " p.79", "Verified")
add("員工數（合併）", 8150, "人", "2025-09-30", "不含臨時員工平均 3,448", U_Y25 + " p.8", "Verified")
add("員工數（簡報口徑）", 8864, "人", "2026-09-30", "含 402 名新進畢業生；廣告 2,690、遊戲 3,252、Media&IP 2,355、全社 556、投資育成 11", U_DK, "Interested-party", "公司簡報自揭，口徑與有價證券報告書不同")
add("股利每股", 20, "日圓", FY["FY2026"], "期末", U_TAN, "Verified")
add("股利每股（預想）", 22, "日圓", "FY2027", "公司預想；DOE 5% 政策", U_TAN, "Interested-party", "公司指引，管理層股利政策")
# ---- 指引、共識（現價、rf 不入事實檔：v0.2 起建置時讀 software_ai/data/，G14）----
add("公司指引：營收", 1070000, MJ, "FY2027（2026-10～2027-09）", "合併；只有合併，無分部指引", U_TAN, "Interested-party", "公司指引；歷史上保守（FY2026 期初營業利益指引 50–60 十億日圓、實績 77.2）")
add("公司指引：營業利益", 66000, MJ, "FY2027", "合併；年增 −14.6%", U_TAN, "Interested-party", "公司指引；同上")
add("公司指引：歸屬母公司淨利", 35000, MJ, "FY2027", "合併", U_TAN, "Interested-party", "公司指引")
add("公司指引：營業利益（期初）", 55000, MJ, "FY2026", "期初指引 50,000–60,000 區間中點；實績 77,249", U_GB25, "Interested-party", "公司指引；區間式指引因遊戲事業難預測")
add("公司指引：營業利益（期初）", 42000, MJ, "FY2025", "期初指引 420 億（第三方簡報轉載，未回原檔）；實績 71,702", U_DK, "Interested-party", "公司指引")
add("5 年 Beta", 0.64, "倍", "2026-10-22 頁面", "資料商 5 年月報酬；Investing.com 2026-12-24 頁面為 0.68", "https://stockanalysis.com/quote/tyo/4751/statistics/", "Verified")
add("AI：公司自建 AI 代理", "極（創意製作）、審查 AI、CA-GAS（搜尋廣告帳戶設定，新）、自動績效 AI（新）、CA Assistant", "文字", "FY2026", "公司簡報揭露；無營收、token 量或任務量", U_DK, "Interested-party", "管理層對市場說明 AI 投資")
add("AI：ChatGPT 廣告銷售", "極予測TD 開始販售 ChatGPT 廣告", "文字", "FY2026 Q3（2026-08-07 報導）", "僅文字，無金額", U_GB3Q, "Interested-party", "管理層對市場說明 AI 機會")
add("AI：組織", "2026-06 設 AI 搜尋行銷部門與 Next（趨勢媒體）部門", "文字", "2026-06", "僅文字", U_DK + "；" + U_GB3Q, "Interested-party", "管理層對市場說明")
add("ABEMA 週活躍使用者", 30, "百萬人", "2026-07～09 平均", "YoY +12.0%", U_DK, "Interested-party", "公司自揭 KPI")
add("ABEMA 營收", 67100, MJ, "FY2026", "YoY +15.4%；營業利益 +0.2 十億（不含特別獎勵）", U_DK, "Interested-party", "公司自揭 KPI")
add("遊戲海外營收占比", 0.281, "比率", "FY2026", "", U_DK, "Interested-party", "公司自揭 KPI")
add("廣告主數量", 1400, "家", "2025", "公司簡報所載", U_ADV, "Interested-party", "公司自揭 KPI")
add("股票回購（已公告）", 12000, MJ, "2026-11-12～2027-01-29", "上限金額；尚未執行，不入股數與現金", U_DK, "Interested-party", "公司公告")


def write():
    p = os.path.join(HERE, "data", "facts_cyberagent.csv")
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        for m, v, u, per, basis, src, tag, inc in R:
            w.writerow([m, v, u, per, basis, src, "2026-12-24" if "2026-12-24 讀取" in src else D, tag, inc])
    return p


def get(metric, period_prefix):
    """依指標與期間前綴取值（build_cyberagent.py 用）。"""
    hit = [r for r in R if r[0] == metric and r[3].startswith(period_prefix)]
    if len(hit) != 1:
        raise KeyError((metric, period_prefix, len(hit)))
    return hit[0][1]


def row(metric, period_prefix):
    hit = [r for r in R if r[0] == metric and r[3].startswith(period_prefix)]
    if len(hit) != 1:
        raise KeyError((metric, period_prefix, len(hit)))
    return hit[0]


if __name__ == "__main__":
    print(write(), len(R), "列")
