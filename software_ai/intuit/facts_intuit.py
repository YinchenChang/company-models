#!/usr/bin/env python3
"""Intuit（Nasdaq：INTU）事實總帳：產生 data/facts_intuit.csv；build_intuit.py 也 import 本檔的 QDATA（歷史數字只在這裡寫一次）。
每列：指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因。標記只用 Verified／Interested-party／Analogy／Assumed／Derived。
金額單位：百萬美元（除非另註）。會計年度 7 月制：FY2026＝2025-08-01～2026-07-31；Q1 FY2027＝2026-08-01～2026-10-31（2026-11-19 公布）。
擷取日一律 2026-12-07。SEC 原文以 curl 直接讀 www.sec.gov/Archives 原檔（逐表核對）；公司 IR 事實表（fact sheet PDF）、StockAnalysis、Yahoo Finance
經 WebFetch 摘要模型轉錄，未逐字人工核對，標記與來源誘因照實寫。
用法：python3 software_ai/intuit/facts_intuit.py
"""
import csv, os

HERE = os.path.dirname(os.path.abspath(__file__))
D = "2026-12-07"
SEC = "https://www.sec.gov/Archives/edgar/data/896878/"
K10 = SEC + "000089687826000037/intu-20260731.htm（Form 10-K FY2026，2026-09-09；SEC 0000896878-26-000037）"
Q1F27 = SEC + "000089687826000045/intu-20261031.htm（Form 10-Q Q1 FY2027，2026-11-19；SEC 0000896878-26-000045）"
Q1F26 = SEC + "000089687825000048/intu-20251031.htm（Form 10-Q Q1 FY2026，2025-11-20；SEC 0000896878-25-000048）"
Q2F26 = SEC + "000089687826000014/intu-20260131.htm（Form 10-Q Q2 FY2026，2026-02-26；SEC 0000896878-26-000014）"
Q3F26 = SEC + "000089687826000025/intu-20260430.htm（Form 10-Q Q3 FY2026，2026-05-20；SEC 0000896878-26-000025）"
PR1 = SEC + "000089687826000043/fy27q1earningspressrelease.htm（8-K 附件 99.01 新聞稿，2026-11-19；SEC 0000896878-26-000043）"
PR4 = SEC + "000089687826000029/fy26q4earningspressrelease.htm（8-K 附件 99.01 新聞稿，2026-08-25；SEC 0000896878-26-000029）"
FS = "https://investors.intuit.com/_assets/_b4ed388223eb7bdc234d29d1bed3b0ba/intuit/db/946/10425/fact_sheet/Q1_FY27_Fact_Sheet_External_vShared.pdf（公司 IR Q1 FY27 Fact Sheet，2026-11-19；WebFetch 摘要轉錄）"
SA_ST = "https://stockanalysis.com/stocks/intu/statistics/（頁面最後更新 2026-12-06）"
SA_FC = "https://stockanalysis.com/stocks/intu/forecast/（S&P Global 資料；頁面更新 2026-11-11，檢查日 2026-11-13）"
YF = "https://finance.yahoo.com/quote/INTU/key-statistics/（WebFetch 快取 2026-10-21）"
IV = "公司自揭 KPI／指引／管理層說法：有呈現成長與可達成的誘因"
IV_SV = "賣方預估／目標價：賣方有維持客戶關係與評等立場的誘因；資料商轉載"
NF = "未找到"
V, IP, AN, AS, DE = "Verified", "Interested-party", "Analogy", "Assumed", "Derived"

# 期間欄：FY2024、FY2025、FY2026（7 月制）、Q1 FY2026（2025-08-01～10-31）、Q1 FY2027（2026-08-01～10-31）
PER = ["FY2024（2023-08-01～2024-07-31）", "FY2025（2024-08-01～2025-07-31）", "FY2026（2025-08-01～2026-07-31）", "Q1 FY2026（2025-08-01～10-31）", "Q1 FY2027（2026-08-01～10-31）"]
SRC_IS = [K10 + " p.55 損益表", K10 + " p.55 損益表", K10 + " p.55 損益表", Q1F27 + " p.3 損益表（比較欄）", Q1F27 + " p.3 損益表"]
SRC_CF = [K10 + " p.59–60 現金流量表", K10 + " p.59–60 現金流量表", K10 + " p.59–60 現金流量表", Q1F27 + " p.6 現金流量表（比較欄）", Q1F27 + " p.6 現金流量表"]
SRC_REV = [K10 + " p.93 附註 14、p.40–42 MD&A", K10 + " p.93 附註 14、p.40–42 MD&A", K10 + " p.93 附註 14、p.40–42 MD&A", Q1F27 + " p.29 附註 12（Q1 FY26 已依 Mailchimp 獨立分部重編）", Q1F27 + " p.29 附註 12"]
SRC_REV_OLD = [K10 + " p.93", K10 + " p.93", K10 + " p.93", Q1F26 + " p.28 營收分類表（重編前口徑）", Q1F27 + " p.29（Online Services 999 ＋ Mailchimp 313 相加）"]
SRC_FS = [NF, FS, FS, Q1F27 + " p.29 附註 12（重編）", Q1F27 + " p.29 附註 12"]

# ---- QDATA：key → (標籤, [FY2024, FY2025, FY2026, Q1 FY2026, Q1 FY2027], 單位, 口徑說明, 來源清單, 標記) ----
QDATA = {}


def q(key, label, vals, unit="百萬美元", basis="US GAAP 合併", src=None, tag=V, tags=None):
    QDATA[key] = dict(label=label, vals=vals, unit=unit, basis=basis, src=src or [K10] * 5, tag=tag, tags=tags)


# 營收（合併與損益表科目）
q("rev", "合併營收", [16285, 18831, 21448, 3885, 4354], src=SRC_IS)
q("rev_svc", "Service 營收", [13861, 16400, 18911, 3497, 3933], src=SRC_IS)
q("rev_prod", "Product and other 營收", [2424, 2431, 2537, 388, 421], src=SRC_IS)
# 營收線
q("qbo", "QuickBooks Online Accounting 營收", [3379, 4120, 5051, 1206, 1434], src=SRC_REV)
q("osv_old", "Online Services 營收（含 Mailchimp；公司 FY2026 以前口徑）", [3513, 4182, 4867, 1145, 1312], basis="US GAAP；FY2026 以前口徑含 Mailchimp；Q1 FY2027＝999＋313（Derived）", src=SRC_REV_OLD, tags=[V, V, V, V, DE])
q("mc", "Mailchimp 營收", [NF, 1287, 1272, 317, 313], basis="Mailchimp 自 2026-08-01 起為獨立營運分部（FY2027 起報告分部）；FY2025、FY2026 取自公司 Fact Sheet", src=[NF, FS, FS, Q1F27 + " p.29 附註 12（重編）", Q1F27 + " p.29 附註 12"], tags=[NF, IP, IP, V, V])
q("osv", "Online Services 營收（不含 Mailchimp）", [NF, 2895, 3595, 828, 999], basis="不含 Mailchimp；FY2025／FY2026 取自公司 Fact Sheet（與 10-K 的含 Mailchimp 數減 Mailchimp 一致）", src=[NF, FS, FS, Q1F27 + " p.29", Q1F27 + " p.29"], tags=[NF, IP, IP, V, V])
q("dska", "QuickBooks Desktop Accounting 營收", [1575, 1672, 1801, 356, 364], src=SRC_REV)
q("dsks", "Desktop Services and Supplies 營收", [1066, 1103, 1145, 284, 286], src=SRC_REV)
q("gbs_old", "Global Business Solutions 營收（含 Mailchimp；公司 FY2026 以前口徑）", [9533, 11077, 12864, 2991, 3396], basis="US GAAP；FY2026 以前口徑含 Mailchimp；Q1 FY2027＝3,083＋313（Derived）", src=SRC_REV_OLD, tags=[V, V, V, V, DE])
q("gbs", "Global Business Solutions 營收（不含 Mailchimp；FY2027 起報告分部）", [NF, 9790, 11592, 2674, 3083], basis="不含 Mailchimp；FY2025／FY2026 取自公司 Fact Sheet", src=[NF, FS, FS, Q1F27 + " p.28 附註 12（重編）", Q1F27 + " p.28 附註 12"], tags=[NF, IP, IP, V, V])
q("tt", "TurboTax 營收", [4508, 4933, 5296, 198, 199], src=SRC_REV)
q("ck", "Credit Karma 營收", [1645, 2200, 2641, 651, 708], src=SRC_REV)
q("pt", "ProTax 營收", [599, 621, 647, 45, 51], src=SRC_REV)
q("cons", "Consumer 營收", [6752, 7754, 8584, 894, 958], src=SRC_REV)
# 成本與費用
q("c_svc", "Cost of service revenue", [3250, 3624, 4016, 824, 992], src=SRC_IS)
q("c_prod", "Cost of product and other revenue", [69, 68, 63, 15, 14], src=SRC_IS)
q("am_t", "Amortization of acquired technology", [146, 156, 174, 44, 44], src=SRC_IS)
q("sm", "Selling and marketing", [4312, 5035, 5534, 1082, 1134], src=SRC_IS)
q("rd", "Research and development", [2754, 2928, 3376, 843, 788], src=SRC_IS)
q("ga", "General and administrative", [1418, 1601, 1623, 422, 382], src=SRC_IS)
q("am_o", "Amortization of other acquired intangible assets", [483, 481, 485, 121, 121], src=SRC_IS)
q("restr", "Restructuring", [223, 15, 293, 0, 11], src=SRC_IS)
q("ebit", "營業利益（GAAP，公司揭露）", [3630, 4923, 5884, 534, 868], src=SRC_IS)
q("int_exp", "Interest expense", [242, 247, 256, 58, 72], src=SRC_IS)
q("int_oth", "Interest and other income, net", [162, 158, 389, 85, 170], basis="含長期投資已實現與未實現損益（FY2026 180；Q1 FY2027 119）", src=SRC_IS)
q("ebt", "稅前利益（公司揭露）", [3550, 4834, 6017, 561, 966], src=SRC_IS)
q("tax", "所得稅費用", [587, 965, 1451, 115, 271], src=SRC_IS)
q("ni", "稅後淨利", [2963, 3869, 4566, 446, 695], src=SRC_IS)
q("eps", "稀釋 EPS（US$）", [10.43, 13.67, 16.46, 1.59, 2.59], unit="US$", src=SRC_IS)
q("sh", "加權平均稀釋股數（M）", [284, 283, 277, 281, 268], unit="M股", src=SRC_IS)
# 現金流量表
q("dep", "Depreciation", [159, 172, 187, 44, 47], src=SRC_CF)
q("amort", "Amortization of acquired intangible assets（現金流量表）", [630, 637, 659, 165, 165], src=SRC_CF)
q("sbc", "股票薪酬費用（現金流量表加回；不含雇主薪資稅）", [1940, 1968, 2056, 543, 495], src=SRC_CF, basis="US GAAP；FY2024 含重組內 25")
q("capex", "資本支出（購置不動產設備＋內部使用軟體資本化）", [250, 124, 221, 38, 75], basis="FY2024–FY2026＝Purchases of property and equipment（191／84／175）＋Capitalization of internal use software（59／40／46）；Q1 季報現金流量表只列 Purchases of property and equipment（內部使用軟體資本化併入 Other）", src=SRC_CF)
q("wc", "營運資產與負債變動合計（現金流量表；負值＝現金流出）", [-429, -206, -4, -636, -349], src=SRC_CF)
q("ocf", "營運現金流", [4884, 6207, 8838, 637, 1062], src=SRC_CF)
q("cash_pd", "現金股利支付", [1034, 1189, 1347, 341, 378], src=SRC_CF)
q("buyb", "現金回購庫藏股", [1988, 2772, 5412, 854, 1472], src=SRC_CF)
# 分部營業利益（附註 14／12；供對照）
q("seg_gbs_oi", "Global Business Solutions 分部營業利益（FY2024–FY2026 為含 Mailchimp 口徑；FY2025／FY2026 不含 Mailchimp 取自 Fact Sheet：7,553／8,928）", [7173, 8476, 9887, 2105, 2353], basis="口徑不同請讀標籤；Q1 FY2026（重編）與 Q1 FY2027 為不含 Mailchimp", src=[K10 + " p.93", K10 + " p.93", K10 + " p.93", Q1F27 + " p.28", Q1F27 + " p.28"])
q("seg_cons_oi", "Consumer 分部營業利益", [5012, 5760, 6308, 584, 628], src=[K10 + " p.93", K10 + " p.93", K10 + " p.93", Q1F27 + " p.28", Q1F27 + " p.28"])
q("seg_mc_oi", "Mailchimp 分部營業利益", [NF, 548, 604, 139, 202], basis="分部費用只含直接銷售行銷、產品開發、客戶成功與直接成本（平台層成本在 unallocated corporate items）", src=[NF, FS, FS, Q1F27 + " p.28", Q1F27 + " p.28"], tags=[NF, IP, IP, V, V])

# 檢核（建置前自檢；失敗即中止）
def _chk():
    errs = []
    for i in range(5):
        r = QDATA
        def g(k): return r[k]["vals"][i]
        if g("rev") != g("rev_svc") + g("rev_prod"): errs.append(("rev=svc+prod", i))
        if g("gbs_old") != g("qbo") + g("osv_old") + g("dska") + g("dsks"): errs.append(("gbs_old", i))
        if g("cons") != g("tt") + g("ck") + g("pt"): errs.append(("cons", i))
        if g("rev") != g("gbs_old") + g("cons"): errs.append(("rev=gbs_old+cons", i))
        if isinstance(g("mc"), (int, float)) and g("gbs") != NF:
            if g("gbs") + g("mc") != g("gbs_old"): errs.append(("gbs+mc", i))
            if g("osv") + g("mc") != g("osv_old"): errs.append(("osv+mc", i))
            if g("gbs") != g("qbo") + g("osv") + g("dska") + g("dsks"): errs.append(("gbs lines", i))
        op = g("rev") - (g("c_svc") + g("c_prod") + g("am_t") + g("sm") + g("rd") + g("ga") + g("am_o") + g("restr"))
        if op != g("ebit"): errs.append(("ebit", i, op, g("ebit")))
        if g("ebit") - g("int_exp") + g("int_oth") != g("ebt"): errs.append(("ebt", i))
        if g("ebt") - g("tax") != g("ni"): errs.append(("ni", i))
    if errs: raise SystemExit("facts 自檢失敗：" + repr(errs))


_chk()

F = []


def f(metric, val, unit, period, basis, src, tag, inc=""):
    F.append([metric, val, unit, period, basis, src, D, tag, inc])


for k, d in QDATA.items():
    tags = d["tags"] or [d["tag"]] * 5
    for i in range(5):
        v = d["vals"][i]
        f(d["label"], v, d["unit"], PER[i], d["basis"], d["src"][i], tags[i] if v != NF else NF, IV if tags[i] == IP else "")

# ---- 其他事實（單點）----
f("TurboTax Live 占 TurboTax 營收比重", 0.53, "比例", "FY2026", "TurboTax Live（專家協助、專家代辦）營收占 TurboTax 營收；TurboTax Live 營收年增 37%", PR4 + " Business Segment Results", IP, IV)
f("美國 TurboTax 聯邦申報件數（合計）", 39.0, "百萬件", "FY2026", "桌面 4.1、線上 34.9；FY2025 合計 39.9（桌面 4.4、線上 35.5）；年減 2%", PR4 + " TurboTax Federal Unit Data", IP, IV)
f("Online Ecosystem 付費客戶數成長", 0.03, "比例", "FY2026（2026-07-31 對 2025-07-31）", "含 QuickBooks Online、QuickBooks Time、Mailchimp 付費客戶與單獨訂閱客戶", K10 + " p.41 MD&A", IP, IV)
f("Online Ecosystem 每客戶平均營收（ARPC）成長", 0.15, "比例", "FY2026", "Online Ecosystem 營收 ÷ 平均線上付費客戶數", K10 + " p.41 MD&A", IP, IV)
f("員工數", 18600, "人", "2026-07-31", "約 18,600 人；2026 年 1–4 月另有約 12,300 名季節性員工（平均）", K10 + " Item 1 Human Capital", V)
f("Credit Karma 營收成長：個人貸款、信用卡、保險三個垂直分項（FY2026 對 FY2025）", "235／101／85", "百萬美元（增額）", "FY2026", "個人貸款 +235、信用卡 +101、保險 +85", K10 + " p.42 MD&A", V)
f("Credit Karma Q1 FY2027 營收增額分項", "個人貸款 +52、保險 +21、信用卡 −16", "百萬美元", "Q1 FY2027", "10-Q 稱受較高利率與消費者行為轉變影響", Q1F27 + " p.39 MD&A", V)
f("重組計畫（2026 Plan）總成本", 315, "百萬美元", "2026-05 核准；累計已認列 304（至 2026-10-31）", "實質完成於 Q1 FY2027；Q1 FY2027 認列 11", Q1F27 + " p.29 附註 13", V)
f("預期未來取得無形資產攤銷（至 2026-10-31）", "FY2027 餘額 475；FY2028 621；FY2029 601；FY2030 598；FY2031 514；之後 1,708；合計 4,517", "百萬美元", "FY2027–FY2031 及以後", "全部（技術與其他取得無形資產）；FY2032、FY2033 逐年金額未揭露", Q1F27 + " p.19 附註 5", V)
f("流通股數", 264.015, "百萬股", "2026-11-12", "10-Q 封面（千股 264,015）", Q1F27 + " 封面", V)
f("未歸屬 RSU 與限制性股票", 12.136, "百萬股", "2026-10-31", "含 12,136 千單位；高階主管的市場條件／績效條件 RSU 未單獨揭露；加權平均授予日公允價值 385.85 美元；未認列成本約 43 億美元、加權期間 2.8 年", Q1F27 + " p.25 附註 10", V)
f("選擇權流通", 1.134, "百萬股", "2026-10-31", "加權平均履約價 558.75 美元，遠高於現價；可行使 733 千股、履約價 524.94 美元；庫藏股法下無稀釋", Q1F27 + " p.25 附註 10", V)
f("優先無擔保票據本金", 6000, "百萬美元", "2026-10-31", "7 檔：2027-07 到期 500（1.35%）至 2053-09 到期 1,250（5.5%）；2026-08 已提前贖回 2026-09 到期的 750", Q1F27 + " p.20 附註 6", V)
f("擔保循環信貸（非追索，資助小企業貸款）本金", 970, "百萬美元", "2026-10-31", "SPV 的負債，只能以 SPV 資產清償；對應 Notes receivable held for investment 1,566＋held for sale 92", Q1F27 + " p.20–21 附註 6；p.5 資產負債表", V)
f("債務本金合計", 6970, "百萬美元", "2026-10-31", "優先票據 6,000＋擔保循環信貸 970；帳面淨值 6,922（未攤銷折價與發行成本 48）", Q1F27 + " p.20 附註 6", V)
f("營業租賃負債合計", 789, "百萬美元", "2026-10-31", "流動 103（併於 Other current liabilities）＋非流動 686", Q1F27 + " p.22 附註 8", V)
f("現金及約當現金", 4042, "百萬美元", "2026-10-31", "公司稱現金與投資 5,321 皆非受限", Q1F27 + " p.5 資產負債表；p.42 MD&A", V)
f("短期投資（Investments；公司自有）", 1279, "百萬美元", "2026-10-31", "不含 Funds receivable and amounts held for customers", Q1F27 + " p.5 資產負債表", V)
f("長期投資", 371, "百萬美元", "2026-10-31", "非營業權益與債權投資帳面值；Q1 FY2027 認列已實現與未實現利得 119", Q1F27 + " p.5 資產負債表；p.41", V)
f("非控制權益", 0, "百萬美元", "2026-10-31", "資產負債表無非控制權益科目", Q1F27 + " p.5 資產負債表", V)
f("有效稅率（排除股票薪酬等離散項目）", 0.24, "比例", "FY2026、Q1 FY2026、Q1 FY2027", "FY2026 稅率約 24%（1,451÷6,017＝24.1%）；FY2025 約 20%（排除離散項目後約 24%）；Q1 FY2027 約 28%（排除離散項目後約 24%）；與聯邦稅率 21% 的差異主要來自州稅與不可扣抵的股票薪酬", K10 + " p.45；" + Q1F27 + " p.23", V)
f("預計 FY2027 繳納所得稅", 2000, "百萬美元", "FY2027", "公司稱約 20 億美元，主要在下半年", Q1F27 + " p.43 MD&A", IP, IV)
f("季股利", 1.38, "US$/股/季", "2026-11 宣告；2027-01-15 發放", "較去年同期 +15%", PR1, V)
f("回購授權餘額", 6400, "百萬美元", "2026-10-31", "Q1 FY2027 回購 4.6 百萬股、金額 15 億（含 22 於十月底成交、十一月初交割）", Q1F27 + " p.24 附註 10", V)
f("Mailchimp 出售協議", "約 3,680 百萬美元（現金 3,310＋Bending Spoons 普通股 368）", "百萬美元", "2026-11-19 簽約；預計 2027 日曆年初交割", "未交割、受監管核准與慣例條件約束；交割後預計認列稅前利得（金額取決於帳面淨值、調整與股票交割日公允價值）；現金用於 FY2027 回購；股票有 6 個月出售限制；指引不含此交易", Q1F27 + " 附註 14；" + PR1, V)
f("公司 FY2027 指引：合併營收", "23,081–23,365（+8% 至 +9%）", "百萬美元", "FY2027", "2026-11-19 更新（2026-08-25 原指引為 23,279–23,512，因 Credit Karma 下調）；不含 Mailchimp 出售", PR1, IP, IV)
f("公司 FY2027 指引：Global Business Solutions／TurboTax／Credit Karma／ProTax／Consumer／Mailchimp", "13,068–13,158／5,377–5,453／2,721–2,826／659–662／8,757–8,941／1,256–1,266", "百萬美元", "FY2027", "Credit Karma 自 2,919–2,973（+11% 至 +13%）降為 2,721–2,826（+3% 至 +7%）；其餘分線不變", PR1, IP, IV)
f("公司 FY2027 指引：GAAP 營業利益／稀釋 EPS", "7,408–7,490（+26% 至 +27%）／20.12–20.36", "百萬美元／US$", "FY2027", "重申；Non-GAAP（自 FY2027 起不再排除股票薪酬）8,063–8,145／22.88–23.12", PR1, IP, IV)
f("公司 Q2 FY2027 指引", "營收 4,931–4,954（+6% 至 +7%）；GAAP 營業利益 971–988；GAAP EPS 2.55–2.60", "百萬美元", "Q2 FY2027（2026-11-01～2027-01-31）", "不含 Mailchimp 出售", PR1, IP, IV)
f("公司 FY2027 資本支出指引", 255, "百萬美元", "FY2027", "FY2024–FY2026 為 250／124／221", FS, IP, IV)
f("公司 FY2027 股票薪酬指引", 2020, "百萬美元", "FY2027", "Non-GAAP 營業利益指引含 2,020 的股票薪酬（2026-08-25 新聞稿註 1）；Non-GAAP 自 2026-08-01 起不再排除股票薪酬", PR4 + " 指引表註 1", IP, IV)
f("Non-GAAP 稅率", 0.24, "比例", "FY2026 與 FY2027", "長期 non-GAAP 稅率", PR1 + " About Non-GAAP", IP, IV)
f("AI 相關揭露：營收", NF, "—", "—", "10-K、10-Q、新聞稿與 Fact Sheet 皆未揭露 AI 營收、AI 代理任務數、每任務價格或每任務 token；公司稱「AI-driven expert platform」、AI agents 與 AI-enabled human experts 提供 done-for-you 體驗，Intuit Assist／Intuit Intelligence 為產品名", K10 + " Item 1；" + Q1F27 + " p.32–33", NF)
f("AI 風險揭露（原文）", "providers of general-purpose AI technologies 可能降低進入障礙；third parties may deploy AI technologies in a manner that reduces customer demand for our products and services", "—", "FY2026", "競爭風險因素與 AI 風險因素", K10 + " Item 1A（p.14–20）", V)
f("市場共識：目標價（S&P Global，34 位）", 407.89, "US$", "2026-11-11 更新（頁面檢查 2026-11-13，早於 Q1 FY2027 財報 2026-11-19）", "平均 407.89；中位 400；高 732；低 290；評等 Buy", SA_FC, IP, IV_SV)
f("市場共識：FY2027 營收（29 位）", 23400, "百萬美元", "FY2027", "平均 23.4B（高 23.5B、低 23.3B）；頁面早於 Q1 財報與 Credit Karma 指引下調", SA_FC, IP, IV_SV)
f("市場共識：FY2027 EPS（non-GAAP）", 23.80, "US$", "FY2027", "高 29.21、低 21.83；non-GAAP 口徑（FY2027 起含股票薪酬）；頁面早於 Q1 財報", SA_FC, IP, IV_SV)
f("Beta（5 年）", 0.98, "—", "頁面更新 2026-12-06", "StockAnalysis 統計頁", SA_ST, DE)
f("Beta（5 年月資料）", 1.01, "—", "WebFetch 快取 2026-10-21", "Yahoo Finance 統計頁（快取較舊）", YF, DE)
f("52 週價格變動", -0.5729, "比例", "2026-12-04 前 52 週", "StockAnalysis；Yahoo 快取（2026-10-21）：52 週高 689.17、低 252.84", SA_ST, DE)

if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_intuit.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(F)
    print("寫出", out, len(F), "列")
