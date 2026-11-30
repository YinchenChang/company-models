#!/usr/bin/env python3
"""Recruit Holdings（6098）事實總帳：build_recruit.py 的 Q 頁與 data/facts_recruit.csv 都由本檔產生（單一來源）。

每列：鍵、指標、數值、單位、期間（會計年度起訖）、口徑、出處（文件名＋頁碼或段落＋URL）、擷取日、標記、來源誘因。
金額單位＝百萬日圓，除非「單位」欄另註。FY＝4 月制，FY2025＝2025-04～2026-03（公司自己的命名）。
標記：Verified（法定申報／公司決算原文）、Interested-party（公司自揭 KPI、指引、法說口頭、賣方）、Derived（由原文加減乘除）、
Analogy／Assumed（本檔不放，放 In 頁）。外部頁面一律由 WebFetch 取得（摘要器轉錄，數字已以分部加總＝合併、EBITDA+S 調節等內部一致性核對）。
"""
import csv, os, sys

D = "2026-11-29"
U = "https://recruit-holdings.com/en/ir/library/upload/"
SRC = {
    "E26Q2": "決算說明（Earnings Release）FY2026 Q2 Recruit_202703Q2_earnings_en.pdf（2026-11-11）https://file.recruit-holdings.com/files/en/Recruit_202703Q2_earnings_en.pdf",
    "S26Q2": "決算短信（Summary）FY2026 Q2 Recruit_202703Q2_summary_en.html（2026-11-11）" + U + "Recruit_202703Q2_summary_en.html",
    "P26Q2": "簡報 FY2026 Q2 Recruit_202703Q2_presentation_en.html（2026-11-11）" + U + "Recruit_202703Q2_presentation_en.html",
    "C26Q2": "法說會逐字稿 FY2026 Q2 Recruit_202703Q2_call-transcript_en.html（2026-11-11）" + U + "Recruit_202703Q2_call-transcript_en.html",
    "S26Q1": "決算短信 FY2026 Q1 Recruit_202703Q1_summary_jp.pdf（2026-08-07）https://file.recruit-holdings.com/files/ja/Recruit_202703Q1_summary_jp.pdf",
    "E25Q4": "決算說明 FY2025 Q4（年度）Recruit_202603Q4_earnings_en.html（2026-05-15）" + U + "Recruit_202603Q4_earnings_en.html",
    "C25Q4": "法說會逐字稿 FY2025 Q4 Recruit_202603Q4_call-transcript_en.html（2026-05-15）" + U + "Recruit_202603Q4_call-transcript_en.html",
    "E25Q3": "決算說明 FY2025 Q3 recruit_202603Q3_earnings_en（2026-02）" + U + "recruit_202603Q3_earnings_en/",
    "E24Q4": "決算說明 FY2024 Q4（年度）Recruit_202503Q4_earnings_en.html（2025-05）" + U + "Recruit_202503Q4_earnings_en.html",
    "SHASHI": "第二來源：the-shashi.com/tse/6098/segment/（有價證券報告書整理頁）",
    "PX1": "traders.co.jp/stocks/61_6098（2026-11-27 15:30，15 分鐘延遲）https://www.traders.co.jp/stocks/61_6098",
    "PX2": "minkabu.jp/stock/6098（11/27 最新價、11/26 前日終値）https://minkabu.jp/stock/6098",
    "SA": "stockanalysis.com/quote/tyo/6098/statistics/（頁面價格日 2026-10-23）",
    "MOF": "財務省 国債金利 jgbcme.csv 10 年（2026-11-26）；software_ai/data/batch2_market_params.json",
}
IP_CO = "公司管理層：向市場說明業績與策略的誘因"
IP_ST = "賣方：目標價與評等受業務關係與預期影響"

F = []   # (key, metric, value, unit, period, basis, src, tag, incentive)


def f(key, metric, value, unit, period, basis, src, tag="Verified", inc=""):
    F.append((key, metric, value, unit, period, basis, SRC.get(src, src), tag, inc))


# ---------------- 合併損益（IFRS，百萬日圓） ----------------
FYS = {"FY2023": ("2023-04～2024-03", "E24Q4"), "FY2024": ("2024-04～2025-03", "E25Q4"), "FY2025": ("2025-04～2026-03", "E25Q4")}
PL = {  # 期間: (營收, 營業成本, 毛利, SG&A, 其他營業收益, 其他營業費用, 營業利益, 關聯企業損益, 金融收益, 金融費用, 稅前利益, 所得稅, 當期利益, 歸屬母公司, 基本EPS)
    "FY2023": (3416492, 1451961, 1964530, 1521355, 7388, 48036, 402526, -1356, 55930, 30859, 426241, 71645, 354596, 353654, 225.99),
    "FY2024": (3557478, 1471834, 2085644, 1558654, 3387, 39834, 490542, -8810, 56037, 10625, 527143, 118983, 408159, 408504, 271.44),
    "FY2025": (3697351, 1509156, 2188195, 1527672, 13117, 43073, 630567, -10135, 34708, 10521, 644618, 147938, 496680, 496912, 349.78),
    "H1FY2025": (1793584, 729133, 1064450, 739634, 9591, 20881, 313525, -3802, 16462, 3257, 322928, 74596, 248331, 248380, 173.12),
    "H1FY2026": (2139998, 816161, 1323836, 810676, 6036, 5457, 513739, -2767, 20613, 3567, 528017, 116586, 411431, 411633, 296.01),
}
NAMES = ["rev", "cogs", "gp", "sga", "ooi", "ooe", "oi", "assoc", "fin_i", "fin_c", "pbt", "tax", "profit", "nio", "eps"]
for per, vals in PL.items():
    label = {"H1FY2025": "H1 FY2025（2025-04～2025-09）", "H1FY2026": "H1 FY2026（2026-04～2026-09）"}.get(per)
    rng = label or f"{per}（{FYS[per][0]}）"
    src = "E26Q2" if per.startswith("H1") else FYS[per][1]
    pg = "p.9 損益表" if per.startswith("H1") else ("p.17 損益表" if per != "FY2023" else "財務報表（損益表）")
    for n, v in zip(NAMES, vals):
        mt = {"rev": "合併營收（Revenue）", "cogs": "營業成本（Cost of sales）", "gp": "毛利（Gross profit）", "sga": "SG&A", "ooi": "其他營業收益", "ooe": "其他營業費用",
              "oi": "營業利益（Operating income，IFRS）", "assoc": "關聯企業與合資損益", "fin_i": "金融收益", "fin_c": "金融費用", "pbt": "稅前利益", "tax": "所得稅費用",
              "profit": "當期利益", "nio": "歸屬母公司淨利", "eps": "基本 EPS"}[n]
        f(f"{n}_{per}", mt, v, "日圓" if n == "eps" else "百萬日圓", rng, "IFRS，合併", f"{SRC[src].split('（')[0]} {pg}；" + SRC[src], "Verified")
f("eps_dil_H1FY2026", "稀釋 EPS", 293.06, "日圓", "H1 FY2026", "IFRS", "E26Q2", "Verified")
f("eps_dil_H1FY2025", "稀釋 EPS", 171.70, "日圓", "H1 FY2025", "IFRS", "E26Q2", "Verified")

# ---------------- 分部（總營收＝外部＋分部間；分部利益＝EBITDA+S） ----------------
SEG = {  # 期間: {分部: (營收, EBITDA+S)}；FY2023 為舊口徑（Matching & Solutions；HR Solutions 尚在其中）
    "FY2023": {"hrt": (1011820, 344390), "mmt": (807842, 163665), "stf": (1634239, 97947), "adj": (-37409, -7606), "cons": (3416492, 598397)},
    "FY2024": {"hrt": (1372252, 452818), "mmt": (539518, 137180), "stf": (1666994, 97422), "adj": (-21287, -8532), "cons": (3557478, 678889)},
    "FY2025": {"hrt": (1458419, 549995), "mmt": (564662, 154976), "stf": (1703436, 99744), "adj": (-29166, -10326), "cons": (3697351, 794390)},
    "H1FY2025": {"hrt": (697517, 254301), "mmt": (281249, 89799), "stf": (829456, 54644), "adj": (-14638, -4176), "cons": (1793584, 394569)},
    "H1FY2026": {"hrt": (945521, 449250), "mmt": (291407, 91471), "stf": (917525, 55110), "adj": (-14455, -5030), "cons": (2139998, 590801)},
}
SEGN = {"hrt": "HR Technology", "mmt": "Marketing Matching Technologies（MMT）", "stf": "Staffing", "adj": "Adjustments（分部間消除與公司費用）", "cons": "合併"}
for per, d in SEG.items():
    for k, (rv, eb) in d.items():
        if per == "FY2023":
            rng, basis, src = "FY2023（2023-04～2024-03）", "舊口徑：FY2023 為公司當年報告分部（MMT 列＝當時的 Matching & Solutions，HR Solutions 尚在其中，未重編）；分部利益＝adjusted EBITDA（FY2025 起更名 EBITDA+S，算法未變）", "E24Q4"
            pg = "分部資訊附註"
        elif per.startswith("FY"):
            rng, basis, src = f"{per}（{FYS[per][0]}）", "最新口徑：2025-04-01 起 HR Solutions 由 Matching & Solutions 移入 HR Technology，Matching & Solutions 更名 MMT；FY2024 為公司重編值", "E25Q4"
            pg = "p.25 分部資訊"
        else:
            rng, basis, src = ("H1 FY2025（2025-04～2025-09）" if per == "H1FY2025" else "H1 FY2026（2026-04～2026-09）"), "最新口徑（同上）", "E26Q2"
            pg = "p.15 分部資訊"
        nm = SEGN[k]
        f(f"seg_{k}_rev_{per}", f"{nm} 營收（含分部間）", rv, "百萬日圓", rng, basis, f"{SRC[src].split('（')[0]} {pg}；" + SRC[src], "Verified")
        f(f"seg_{k}_ebs_{per}", f"{nm} 分部利益（EBITDA+S）" if k != "cons" else "合併 EBITDA+S", eb, "百萬日圓", rng, basis, f"{SRC[src].split('（')[0]} {pg}；" + SRC[src], "Verified")
f("seg_ext_hrt_FY2025", "HR Technology 對外營收", 1454440, "百萬日圓", "FY2025", "外部客戶", "E25Q4", "Verified")
f("seg_ext_stf_FY2025", "Staffing 對外營收", 1679327, "百萬日圓", "FY2025", "外部客戶", "E25Q4", "Verified")
f("seg_ext_mmt_FY2025", "MMT 對外營收", 563584, "百萬日圓", "FY2025", "外部客戶", "E25Q4", "Verified")

# 分部以下固定揭露的產品線／地區（十億日圓一位小數）
SUB = {
    "us": ("HR Technology：US", {"FY2025": 801.6, "H1FY2026": 551.8}, "E25Q4 p.5／E26Q2 p.5"),
    "eu": ("HR Technology：Europe and Others", {"FY2025": 308.5, "H1FY2026": 202.2}, "同上"),
    "jp": ("HR Technology：Japan", {"FY2025": 348.2, "H1FY2026": 191.4}, "同上"),
    "sjp": ("Staffing：Japan", {"FY2025": 846.8, "H1FY2026": 437.1}, "E25Q4 p.5／E26Q2 p.5"),
    "seua": ("Staffing：Europe, US and Australia", {"FY2025": 856.5, "H1FY2026": 480.4}, "同上"),
    "ml": ("MMT：Lifestyle（Beauty、Dining、Travel、SaaS）", {"FY2025": 293.8, "H1FY2026": 161.5}, "同上"),
    "mh": ("MMT：Housing & Real Estate", {"FY2025": 156.9, "H1FY2026": 76.0}, "同上"),
    "mo": ("MMT：Others", {"FY2025": 113.8, "H1FY2026": 53.7}, "同上"),
}
for k, (nm, d, pg) in SUB.items():
    for per, v in d.items():
        f(f"sub_{k}_{per}", nm + " 營收", v, "十億日圓", "FY2025（2025-04～2026-03）" if per == "FY2025" else "H1 FY2026（2026-04～2026-09）", "公司固定揭露，十億日圓一位小數（加總與分部差 ≤ 0.15）", "E25Q4" if per == "FY2025" else "E26Q2", "Verified")
SUBYOY = {"sjp": 0.035, "seua": 0.18, "ml": 0.098, "mh": -0.001, "mo": -0.073}
for k, v in SUBYOY.items():
    f(f"yoy_{k}_H1FY2026", SUB[k][0] + " H1 FY2026 年增（日圓計）", v, "比率", "H1 FY2026", "日圓計；Staffing 歐美澳含匯率換算", "E26Q2", "Verified")
# HR Technology 美元口徑（百萬美元）
f("usd_us_FY2025", "HR Technology US 營收", 5314, "百萬美元", "FY2025", "美元計", "E25Q4", "Verified")
f("usd_eu_FY2025", "HR Technology Europe and Others 營收", 2045, "百萬美元", "FY2025", "美元計", "E25Q4", "Verified")
f("usd_jp_FY2025", "HR Technology Japan 營收", 2314, "百萬美元", "FY2025", "美元計", "E25Q4", "Verified")
f("usd_tot_FY2025", "HR Technology 合計營收", 9674, "百萬美元", "FY2025", "美元計（區域加總 9,673；公司表列 9,674）", "E25Q4", "Verified")
f("usd_us_H1FY2026", "HR Technology US 營收", 3460, "百萬美元", "H1 FY2026", "美元計（公司表列 US$3.46bn）", "E26Q2", "Verified")
f("usd_eu_H1FY2026", "HR Technology Europe and Others 營收", 1260, "百萬美元", "H1 FY2026", "美元計", "E26Q2", "Verified")
f("usd_jp_H1FY2026", "HR Technology Japan 營收", 1200, "百萬美元", "H1 FY2026", "美元計", "E26Q2", "Verified")
f("usd_tot_H1FY2026", "HR Technology 合計營收", 5930, "百萬美元", "H1 FY2026", "美元計（US$5.93bn）", "E26Q2", "Verified")
for k, v in {"us": 0.334, "eu": 0.288, "jp": 0.006, "tot": 0.242}.items():
    f(f"usdyoy_{k}_H1FY2026", f"HR Technology {k.upper()} H1 FY2026 美元計年增", v, "比率", "H1 FY2026", "美元計", "E26Q2", "Verified")
f("fx_h1_26", "H1 FY2026 平均匯率（Q1 159.38、Q2 159.19）", 159.2, "日圓/美元", "H1 FY2026", "公司簡報／決算短信", "E26Q2", "Verified")
f("fx_h1_25", "H1 FY2025 平均匯率（Q1 144.48、Q2 147.47）", 145.9, "日圓/美元", "H1 FY2025", "決算短信", "S26Q2", "Verified")

# ---------------- 現金流量、折舊、股票薪酬、資本支出 ----------------
f("da_FY2023", "折舊攤銷（現金流量表，含使用權資產）", 117481, "百萬日圓", "FY2023", "IFRS", "E24Q4", "Verified")
f("da_FY2024", "折舊攤銷（現金流量表，含使用權資產）", 109237, "百萬日圓", "FY2024", "IFRS", "E25Q4", "Verified")
f("da_FY2025", "折舊攤銷（現金流量表，含使用權資產）", 107077, "百萬日圓", "FY2025", "IFRS；p.23", "E25Q4", "Verified")
f("dax_FY2024", "折舊攤銷（不含使用權資產折舊，EBITDA+S 口徑）", 71470, "百萬日圓", "FY2024", "分部附註 p.25", "E25Q4", "Verified")
f("dax_FY2025", "折舊攤銷（不含使用權資產折舊，EBITDA+S 口徑）", 70027, "百萬日圓", "FY2025", "分部附註 p.25", "E25Q4", "Verified")
f("dax_H1FY2026", "折舊攤銷（不含使用權資產折舊）", 34851, "百萬日圓", "H1 FY2026", "p.15", "E26Q2", "Verified")
f("dax_H1FY2025", "折舊攤銷（不含使用權資產折舊）", 33939, "百萬日圓", "H1 FY2025", "p.15", "E26Q2", "Verified")
f("sbc_FY2023", "股份基礎給付費用", 79368, "百萬日圓", "FY2023", "IFRS", "E24Q4", "Verified")
f("sbc_FY2024", "股份基礎給付費用", 80429, "百萬日圓", "FY2024", "IFRS", "E25Q4", "Verified")
f("sbc_FY2025", "股份基礎給付費用", 63839, "百萬日圓", "FY2025", "p.23", "E25Q4", "Verified")
f("capex_ppe_FY2024", "購入有形固定資產", 7951, "百萬日圓", "FY2024", "投資活動現金流", "E24Q4", "Verified")
f("capex_int_FY2024", "購入無形資產", 57306, "百萬日圓", "FY2024", "投資活動現金流（欄位對位推得，摘要器註明原文欄位排列不整齊）", "E24Q4", "Verified")
f("capex_ppe_FY2025", "購入有形固定資產", 10702, "百萬日圓", "FY2025", "p.23", "E25Q4", "Verified")
f("capex_int_FY2025", "購入無形資產", 51589, "百萬日圓", "FY2025", "p.23", "E25Q4", "Verified")
f("sbc_usd_FY2025", "股票薪酬（公司揭露，美元）", 408, "百萬美元", "FY2025", "法說會口頭", "C25Q4", "Interested-party", IP_CO)
f("sbc_usd_FY2026g", "股票薪酬 FY2026 公司預期（美元）", 490, "百萬美元", "FY2026", "法說會口頭；約 97% 配置於 HR Technology", "C25Q4", "Interested-party", IP_CO)
f("ocf_H1FY2026", "營業現金流", 466525, "百萬日圓", "H1 FY2026", "p.13", "E26Q2", "Verified")
f("icf_H1FY2026", "投資現金流", -103073, "百萬日圓", "H1 FY2026", "p.13", "E26Q2", "Verified")
f("fcf_H1FY2026", "財務現金流", -202496, "百萬日圓", "H1 FY2026", "p.13", "E26Q2", "Verified")

# ---------------- 資產負債表、股數（2026-09-30） ----------------
f("cash_0930", "現金及約當現金", 872842, "百萬日圓", "2026-09-30", "IFRS", "E26Q2", "Verified")
f("cash_0331", "現金及約當現金", 725578, "百萬日圓", "2026-03-31", "IFRS", "E25Q4", "Verified")
f("borrow_0930", "借款（非流動；無公司債與 CP）", 636, "百萬日圓", "2026-09-30", "IFRS", "E26Q2", "Verified")
f("lease_0930", "租賃負債（流動＋非流動；IFRS 16）", 164430, "百萬日圓", "2026-09-30", "IFRS", "E26Q2", "Verified")
f("lease_0331", "租賃負債（流動 44,020＋非流動 141,610）", 185630, "百萬日圓", "2026-03-31", "IFRS", "E25Q4", "Verified")
f("eq_0930", "權益合計", 1841713, "百萬日圓", "2026-09-30", "IFRS", "E26Q2", "Verified")
f("eqp_0930", "歸屬母公司權益", 1828771, "百萬日圓", "2026-09-30", "IFRS", "E26Q2", "Verified")
f("gcash_0930", "Gross cash（公司定義）", 988200, "百萬日圓", "2026-09-30", "公司定義，含現金以外的短期金融資產；組成未逐項取得", "P26Q2", "Interested-party", IP_CO)
f("sh_issued", "發行股數（含庫藏）", 1472504149, "股", "2026-09-30", "封面／p.2", "E26Q2", "Verified")
f("sh_treas", "庫藏股合計（含信託）", 86326031, "股", "2026-09-30", "p.2：直接持有 44,468,480＋信託 41,857,551", "E26Q2", "Verified")
f("sh_trust", "其中：BIP／ESOP 信託持股", 41857551, "股", "2026-09-30", "p.2", "E26Q2", "Verified")
f("sh_wavg_basic", "基本 EPS 加權平均股數（H1 FY2026，由淨利 ÷ 基本 EPS 推得）", 1390.6, "百萬股", "H1 FY2026", "411,633 ÷ 296.01", "E26Q2", "Derived")
f("sh_wavg_dil", "稀釋 EPS 加權平均股數（由淨利 ÷ 稀釋 EPS 推得）", 1404.6, "百萬股", "H1 FY2026", "411,633 ÷ 293.06", "E26Q2", "Derived")
f("bb_prog", "庫藏股計畫上限金額", 350000, "百萬日圓", "至 2027-03-31", "2026-10-14 變更：上限 64,000,000 股、¥350,000m；期間由 2026-11-30 延至 2027-03-31", "E26Q2", "Verified")
f("bb_cum_1031", "累計買回（至 2026-10-31）", 178135, "百萬日圓", "累計至 2026-10-31", "16,384,200 股", "E26Q2", "Verified")
f("bb_oct", "2026 年 10 月買回", 465, "百萬日圓", "2026-10", "28,200 股", "E26Q2", "Verified")
f("bb_h1", "H1 FY2026 庫藏股取得", 177600, "百萬日圓", "H1 FY2026", "約 16.35 百萬股（法說會）", "C26Q2", "Interested-party", IP_CO)
f("div_h1_26", "中期股利", 13.0, "日圓/股", "FY2026 H1", "FY2026 全年預計 26.00", "E26Q2", "Verified")
f("div_fy25", "FY2025 股利合計", 25.0, "日圓/股", "FY2025", "", "E26Q2", "Verified")
f("emp_FY2025", "員工數（合併，期末）", 45586, "人", "FY2025（2026-03）", "有價證券報告書；分部：Staffing 13,354、HR Technology 18,005、MMT 14,096", "SHASHI", "Verified")

# ---------------- 價格、利率 ----------------
f("px_1127", "收盤價（東證 6098）", 16700, "日圓", "2026-11-27", "東證收盤，15:30", "PX1", "Verified")
f("px_1127_2", "收盤價第二來源", 16700, "日圓", "2026-11-27", "minkabu 最新價 11/27（頁面無時間戳）", "PX2", "Verified")
f("px_1126", "收盤價（前一交易日）", 17245, "日圓", "2026-11-26", "兩源一致", "PX1", "Verified")
f("rf_jp", "日本 10 年期國債殖利率", 0.02704, "比率", "2026-11-26", "MOF jgbcme.csv 10 年欄", "MOF", "Verified")

# ---------------- KPI（公司自揭；Interested-party） ----------------
f("kpi_us_rev_FY2025", "Indeed 美國營收（US$bn）", 5.31, "十億美元", "FY2025", "法說會：+8.8% YoY", "C25Q4", "Interested-party", IP_CO)
f("kpi_us_post_FY2025", "美國付費職缺數年增", -0.07, "比率", "FY2025", "Indeed 全美職缺（公司口徑）", "C25Q4", "Interested-party", IP_CO)
f("kpi_us_arpj_FY2025", "美國 ARPJ 年增", 0.17, "比率", "FY2025", "ARPJ＝美國 HR Technology 營收 ÷ 美國日均職缺數（簡報 slide 40 定義）", "C25Q4", "Interested-party", IP_CO)
f("kpi_us_arpj_Q4FY2025", "美國 ARPJ 年增（Q4 FY2025）", 0.25, "比率", "Q4 FY2025", "同上；Q4 美國營收 US$1.41bn +19.0%，職缺 −5%", "C25Q4", "Interested-party", IP_CO)
f("kpi_us_post_H1FY2026", "美國總職缺數年增", -0.03, "比率", "H1 FY2026（Q2：−2%）", "公司口徑", "C26Q2", "Interested-party", IP_CO)
f("kpi_us_arpj_H1FY2026", "美國 ARPJ 年增", 0.37, "比率", "H1 FY2026（Q2：+39%）", "公司口徑；驅動：Premium Sponsored Jobs 升級銷售與新客戶", "C26Q2", "Interested-party", IP_CO)
f("kpi_us_post_FY2026g", "美國職缺數 FY2026 公司預期", -0.01, "比率", "FY2026", "公司預期", "C26Q2", "Interested-party", IP_CO)
f("kpi_us_arpj_FY2026g", "美國 ARPJ FY2026 公司預期（H2 約 +29%）", 0.33, "比率", "FY2026", "公司預期", "C26Q2", "Interested-party", IP_CO)
f("g_hrt_usd_FY2026", "HR Technology FY2026 營收指引（US$m；2026-11-11 上修）", 11922, "百萬美元", "FY2026", "公司指引 +23.2%；US 6,970、Europe 2,530、Japan 2,410（slide 19）", "P26Q2", "Interested-party", IP_CO)
f("g_hrt_ebs_FY2026", "HR Technology FY2026 EBITDA+S 指引（十億日圓）", 874.4, "十億日圓", "FY2026", "公司指引；率 46.5%", "E26Q2", "Interested-party", IP_CO)
f("g_rev_FY2026", "合併營收 FY2026 指引（十億日圓）", 4230.0, "十億日圓", "FY2026", "2026-08-07 上修後，11-11 維持", "E26Q2", "Interested-party", IP_CO)
f("g_ebs_FY2026", "合併 EBITDA+S FY2026 指引（十億日圓）", 1105.0, "十億日圓", "FY2026", "同上", "E26Q2", "Interested-party", IP_CO)
f("g_oi_FY2026", "營業利益 FY2026 指引（十億日圓）", 945.0, "十億日圓", "FY2026", "同上", "E26Q2", "Interested-party", IP_CO)
f("g_eps_FY2026", "基本 EPS FY2026 指引（日圓）", 543.0, "日圓", "FY2026", "同上", "E26Q2", "Interested-party", IP_CO)
f("g_stf_rev_FY2026", "Staffing FY2026 營收指引（十億日圓）", 1831.0, "十億日圓", "FY2026", "2026-08-07 上修；H2 營收預期 913.4（+4.5%）", "S26Q1", "Interested-party", IP_CO)
f("g_mmt_rev_FY2026", "MMT FY2026 營收指引（十億日圓）", 605.0, "十億日圓", "FY2026", "維持初始", "S26Q1", "Interested-party", IP_CO)
f("kpi_ai_cs_qoq", "Career Scout（求職者 AI 代理）使用者季增", 0.65, "比率", "FY2026 Q2（QoQ）", "公司口徑；絕對人數未揭露", "C26Q2", "Interested-party", IP_CO)
f("kpi_ai_ts_qoq", "Talent Scout 使用企業數季增", 0.40, "比率", "FY2026 Q2（QoQ）", "公司口徑；絕對數未揭露", "C26Q2", "Interested-party", IP_CO)
f("kpi_ai_app70", "經 AI 推薦的應徵占比", 0.70, "比率", "2026-03 前後", "公司口徑", "C25Q4", "Interested-party", IP_CO)
f("kpi_mau_26", "Indeed 月活使用者年增", 0.18, "比率", "2026-03", "公司口徑", "C25Q4", "Interested-party", IP_CO)
f("kpi_emp_n", "使用 Indeed 招聘的雇主數", 3.3, "百萬", "FY2024 期間", "公司口徑（2025-05 決算說明）", "E24Q4", "Interested-party", IP_CO)
f("kpi_applic_flood", "求職者 AI 代理可能每人投遞 100 至 1,000 份應徵", 1000, "份/人（上限，口頭）", "2026-11-11", "執行長口頭，無統計", "C26Q2", "Interested-party", IP_CO)

# ---------------- 市場共識（賣方；Interested-party） ----------------
f("cons_tp", "賣方平均目標價", 18587.5, "日圓", "2026-10-23", "stockanalysis 頁面（16 家）；日期早於 11-27 現價日，標逾期", "SA", "Interested-party", IP_ST)
f("cons_n", "賣方家數", 16, "家", "2026-10-23", "同上", "SA", "Interested-party", IP_ST)
f("beta_sa", "β（5 年，資料商）", 0.99, "倍", "2026-10-23", "stockanalysis 頁面", "SA", "Interested-party", "資料商計算，口徑未揭露")


def rows():
    return [(k, m, v, u, p, b, s, D, t, i) for k, m, v, u, p, b, s, t, i in F]


def val(key):
    for r in F:
        if r[0] == key:
            return r[2]
    raise KeyError(key)


def write_csv(path):
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        for r in rows():
            w.writerow(r[1:])


if __name__ == "__main__":
    here = os.path.dirname(os.path.abspath(__file__))
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(here, "data", "facts_recruit.csv")
    write_csv(out)
    print("facts", len(F), "->", out)
