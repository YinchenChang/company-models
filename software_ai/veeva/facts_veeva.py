# Veeva Systems（VEEV）事實總帳：每個數字一列（指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
# 本檔由 veeva_inputs.py（In 頁輸入與 Hist 頁歷史）自動展開成列，再加 KPI、競爭、AI 定價與賣方對照列；
# 本檔是 data/facts_veeva.csv、data/research_veeva.md 的單一來源（改數字只改 data/inputs/in.csv 或 veeva_inputs.py 的 HIST）。
# 金額：百萬美元（US$M）；股數百萬股；每股 US$（會計年度截止 1 月 31 日）。擷取日 2026-12-21（SEC EDGAR 原文以 curl 取得；StockAnalysis、Yahoo、美國財政部以 WebFetch）。
# 用法：python3 software_ai/veeva/facts_veeva.py   → 寫 data/facts_veeva.csv
import csv
import datetime as dt
import os
import re

import veeva_inputs as HI

HERE = os.path.dirname(os.path.abspath(__file__))
ASOF = "2026-12-21"
SRC = {
    "K26": (HI.K26.split("（")[0], "Veeva 10-K FY2026（截至 2026-01-31）"),
    "Q3Q": (HI.Q3Q.split("（")[0], "Veeva 10-Q Q3 FY2027（截至 2026-10-31）"),
    "Q3PR": (HI.Q3PR.split("（")[0], "8-K 附件 99.1 Q3 FY2027 新聞稿（2026-12-03）"),
    "Q2PR": (HI.Q2PR.split("（")[0], "8-K 附件 99.1 Q2 FY2027 新聞稿（2026-08-26）"),
    "Q1PR": (HI.Q1PR.split("（")[0], "8-K 附件 99.1 Q1 FY2027 新聞稿（2026-06-03）"),
    "Q4PR": (HI.Q4PR.split("（")[0], "8-K 附件 99.1 Q4／FY2026 新聞稿（2026-03-04）"),
    "Q4PR25": (HI.Q4PR25.split("（")[0], "8-K 附件 99.1 Q4／FY2025 新聞稿（2025-03-05）"),
    "Q4PR24": (HI.Q4PR24.split("（")[0], "8-K 附件 99.1 Q4／FY2024 新聞稿（2024-02-29）"),
    "IDAY": (HI.IDAY.split("（")[0], "8-K 附件 99.1 投資人日（2026-11-05；確認 Q3 指引）"),
    "SAS": ("https://stockanalysis.com/stocks/veev/statistics/", "StockAnalysis VEEV statistics（頁面 2026-11-29；β、賣方目標價）"),
    "YHS": ("https://finance.yahoo.com/quote/VEEV/key-statistics/", "Yahoo Finance VEEV key statistics（2026-12-18 收盤；β）"),
    "UST": ("https://home.treasury.gov/resource-center/data-chart-center/interest-rates/daily-treasury-rates.csv/2026/all?type=daily_treasury_yield_curve", "美國財政部 Daily Treasury Par Yield Curve Rates（10 Yr，2026-12-18）"),
    "RELJ": (HI.RELJ, "相對倍數歷史工具輸出（software_ai/data/tools/relmult_hist.py）"),
    "PSJ": (HI.PSJ, "同業 P/S 工具輸出（software_ai/data/tools/peer_ps_current.py）"),
    "TKS": ("software_ai/veeva/data/tokenomics_snapshot_v22.5.json", "Tokenomics v22.5 快照（AI供應鏈）"),
}
V, I, A, AS, D = "Verified", "Interested-party", "Analogy", "Assumed", "Derived"
INC_CO = "公司自訂指標／非 GAAP 口徑或管理層說法，傾向呈現成長與獲利改善；定義可變更"
INC_SELL = "賣方預估與目標價；賣方有評等與投行業務關係"
F = []   # 事實列


def f(metric, val, unit, period, basis, src, tag, inc="", asof=ASOF):
    if tag == I and not inc:
        inc = INC_CO
    F.append([metric, val, unit, period, basis, src, asof, tag, inc if tag == I else ""])


def src_of(text):
    return re.sub(r"\s+", " ", str(text)).replace("\n", " ")


# ---------------- Hist：歷史財報（FY、9M、季；US$M） ----------------
_PRS = {"24": HI.Q4PR24, "25": HI.Q4PR25, "26": HI.Q4PR, "q426": HI.Q4PR, "9m26": HI.Q3PR, "9m27": HI.Q3PR, "q127": HI.Q1PR, "q227": HI.Q2PR, "q327": HI.Q3PR}
for key, lab, vals, tag in HI.HIST:
    for suf, plab, v in zip(HI.HSUF, HI.HLAB, vals):
        if v is None or v == "sum" or (isinstance(v, str)):
            continue
        unit = "US$" if "EPS" in lab else ("百萬股" if "百萬股" in lab else ("家／人" if key in ("cust", "emp") else "US$M"))
        basis = "公司非 GAAP 口徑" if "非 GAAP" in lab else "GAAP；公司報表口徑"
        note = "（Q2、Q4 單季現金流為累計值相減）" if key in ("cfo", "da", "sbc", "ppe", "dtax", "nwc") and suf in ("q227", "q327", "q426") else ""
        f(lab, v, unit, plab, basis + note, f"{_PRS[suf]}｜損益表／現金流量表／調節表", tag)

# ---------------- In 頁輸入（每鍵一列；基準值） ----------------
for it in HI.INP:
    if it[0] == HI.SEC:
        continue
    key, lab, unit, lo, base, hi, tag, src, note, inc = it[:10]
    if isinstance(base, str) and base.startswith("="):
        val = base
    elif isinstance(base, dt.datetime):
        val = base.strftime("%Y-%m-%d")
    else:
        val = base
    rng = "" if (lo is None and hi is None) else f"；區間 {lo}～{hi}"
    f(f"In：{lab}（{key}）", val, unit, "見項目", f"{(note or '')[:200]}{rng}", src_of(src), tag, inc or "")

# ---------------- KPI、競爭與事件 ----------------
f("客戶數（總數／商業解決方案／R&D 與品質）", "1,552／767／1,196", "家", "2026-01-31", "FY2025 1,477／730／1,125；FY2024 1,432／693／1,078（不重複計總數）", f"{HI.K26}｜Item 7 MD&A", V)
f("前 10 大客戶占總營收", 0.28, "比率", "FY2024–FY2026", "『our top 10 customers accounted for 28% of our total revenues』（三個年度相同）；無單一客戶逾 10%", f"{HI.K26}｜Item 1A 風險因子", V)
f("北美以外營收占比", 0.40, "比率", "FY2026", "約 40%", f"{HI.K26}｜Item 1A", V)
f("訂閱營收占比：商業／R&D 與品質", "47%／53%", "比率", "FY2026", "總營收 45%／55%", f"{HI.K26}｜Item 7", V)
f("Vault CRM：前 20 大藥廠承諾數", 14, "家", "Q3 FY2027", "『With all top 20 CRM decisions now complete, Veeva has secured a total of 14 top 20 commitments』；Q3 新增 28 家 Vault CRM 客戶（含 4 家前 20 大）；逾 200 家上線（含 5 家前 20 大）", f"{HI.Q3PR}｜Recent Highlights", I)
f("Vault CRM：前 20 大承諾數（FY2026 年底）", 10, "家", "2026-03-04", "10 家已承諾，預期約 14 家；逾 125 家上線", f"{HI.Q4PR}｜Recent Highlights", I)
f("Salesforce 平台協議", "2025-09-01 到期；過渡期至 2030-09-01", "文字", "10-Q Q3 FY2027", "過渡期內不得對新客戶銷售 Salesforce 平台上的應用，既有客戶席位上限為 2025-09-01 用量的 150%；Veeva CRM 支援到 2029-12-31", f"{HI.Q3Q}｜風險因子", V)
f("CRM 競爭", "Salesforce", "文字", "10-Q Q3 FY2027", "『Salesforce … has announced that certain large Veeva CRM customers have committed to purchasing its CRM solutions and a number of our customers have informed us of their intent to move to Salesforce』；IQVIA 已把其 CRM 軟體授權給 Salesforce", f"{HI.Q3Q}｜風險因子", V)
f("AI 定價：Vault AI 代理", "10% 加價", "文字", "Q3 FY2027", "『Adoption of Vault AI agents … is also expanding, supported by a simple 10% pricing model』；Falcon（代理勞動平台）MLR 已上線、臨床受理、安全與法規代理開發中；AI 營收未揭露", f"{HI.Q3PR}｜Recent Highlights", I)
f("IQVIA 採用 Veeva 臨床營運系統", "eTMF、CTMS、Study Startup、Site Connect", "文字", "Q3 FY2027", "IQVIA 的 CRO 臨床營運標準化於 Veeva；另推 Study Suite（EDC、eCOA、RTSM 經 CRO 交付）", f"{HI.Q3PR}｜Recent Highlights", I)
f("訴訟和解相關費用", 30.627, "US$M", "Q2 FY2026", "非 GAAP 排除；FY2025 另有 5.0", f"{HI.Q4PR}｜調節表", V)
f("併購：Ostro（Rise Healthcare Tech）", 81.833, "US$M", "2026-03-09", "淨現金支出（9M 現金流量表『Acquisitions, net of cash acquired』）；營收貢獻未揭露", f"{HI.Q3Q}｜附註 2", V)
f("購入無形資產攤銷表", 51.270, "US$M", "2026-10-31 餘額", "FY2027 剩餘 4.132、FY2028 14.828、FY2029 14.194、FY2030 10.634、FY2031 4.283、其後 3.199", f"{HI.Q3Q}｜無形資產附註", V)
f("營業租賃負債", 147.970, "US$M", "2026-10-31", "流動 16.0＋非流動 131.9；未計入債務", f"{HI.Q3Q}｜租賃附註", V)
f("回購", 536.397, "US$M", "9M FY2027", "2.961 百萬股，均價 181.15；Q3 69.6（0.298 百萬股、233.75）；授權 20 億（2026-01、兩年期），餘 13 億", f"{HI.Q3Q}｜附註 10", V)
f("有效稅率", "19.1%／21.9%", "比率", "Q3／9M FY2027", "上年 24.5%／24.2%；下降主因 OBBBA 的 FDDEI 扣除", f"{HI.Q3Q}｜所得稅附註與 MD&A", V)
f("員工", 7928, "人", "2026-01-31", "較上年增 637", f"{HI.K26}｜Item 1", V)
f("營收目標", 6000, "US$M", "2030", "『$6 billion revenue run rate target by 2030』", f"{HI.Q4PR}｜CFO 引言", I)
f("FY2027 指引（Q3 更新）", "營收 3,714–3,717；非 GAAP 營業利益約 1,662；非 GAAP EPS 約 9.28", "US$M", "FY2027", "Q4 指引：營收 950–953、非 GAAP 營業利益約 415、EPS 約 2.29", f"{HI.Q3PR}｜Financial Outlook", I)
f("Q3 FY2027 指引（2026-11-05 投資人日重申）", "營收 932–935；非 GAAP 營業利益 417–420", "US$M", "Q3 FY2027", "實績 953.4／435.4，均高於指引上緣", f"{HI.IDAY}", I)
f("同業 P/S（中位；G14）", HI.PP["peer_median_ps"], "倍", HI.PPD, f"{HI.PP_N} 家；市值（收盤×股數）÷最新 TTM 營收；逾期 {HI.PP['n_stale']} 家（{HI.PP_STALE}）", f"{SRC['PSJ'][0]}｜groups.all.peer_median_ps", D)
f("VEEV 現價日 P/S", HI.PP_OWN, "倍", HI.PPD, "市值 270.53×163.769＝44,304 ÷ 近四季營收 3,600.3；StockAnalysis 比率頁 Current 12.31 一致", f"{SRC['PSJ'][0]}｜own_ps", D)
f("相對倍數 geo_base／ps_only／psg_only（工具版，成長比用過去四季；只作對照）", f"{HI.RM['geo_base']:.4f}／{HI.RM['sens']['ps_only']:.4f}／{HI.RM['sens']['psg_only']:.4f}", "x", "窗口至 " + HI.RM_GEN, f"P/S 與 PSG 兩讀數相差 {HI.RM['divergence']:.1%}（{'超過' if HI.RM['divergence_gt_30pct'] else '未達'} 30% 旗標）", f"{SRC['RELJ'][0]}", D)
f("無風險利率（美國 10 年期）", 0.0498, "比率", "2026-12-18", "12-17 4.99%、12-16 4.90%", f"{SRC['UST'][0]}", V)
f("賣方平均目標價（對照）", 325.51, "US$", "2026-11-29 頁面", "30 位；Buy；早於 Q3 財報；只作對照", f"{SRC['SAS'][0]}｜analyst price targets", I, INC_SELL)

NOT_FOUND = [
    "CRM（Veeva CRM＋Vault CRM）營收與席位數：公司只揭露商業解決方案合計（含資料雲、Crossix、PromoMats），CRM 席位占比 crm_sh 為 Assumed",
    "前 20 大藥廠占 CRM 營收比例、6 家未承諾 Vault CRM 者的名單與營收（Salesforce 流失比例 sf_* 為 Assumed）",
    "淨營收留存率與席位淨增減（未揭露）",
    "AI 代理（Vault AI、Falcon）的營收、採用率與『10% 加價』的適用範圍（只有定價結構文字）",
    "每任務 token 與所用模型廠商（10-Q 只說使用第三方大型語言模型）",
    "績效型股權（10-Q 只列選擇權與 RSU）；RSU 預期沒收率",
    "非流通權益投資（其他長期資產扣受限現金後 51.8 未拆分）",
    "Ostro 營收貢獻與 FY2027 以後的併購",
    "FY2028 指引與管理層 FY2028 利益率目標；2030 年 60 億美元年化規模的定義",
    "賣方逐年營收與 EPS 共識（StockAnalysis 頁只列平均目標價）",
    "生技醫藥業務代表人數的產業統計與 AI 影響的量化證據（本模型 repl_* 為 Assumed）",
]
INDISTINGUISHABLE = [
    "商業解決方案訂閱年增（Q1 10.6%→Q3 13.9%）中，Vault CRM 套件加購、資料雲、Crossix 與流失客戶的影響各占多少：公司只揭露合計，分不出來",
    "非 GAAP 營業利益率持平在約 45%（FY2026 44.9%、近四季 44.8%）中，AI 投入、Vault CRM 遷移成本與規模經濟各占多少：分不出來（inc_m 基準 48% 為 Assumed）",
    "R&D 與品質訂閱年增（約 18–19%）中，IQVIA 等 CRO 採用、新產品（LIMS、RTSM、安全）與漲價各占多少：分不出來",
    "相對倍數 P/S 讀數與 PSG 讀數哪一個較可信：兩者相差約 15%（未達 30% 旗標），取幾何平均並在 Sens 列兩單讀數",
]
UNCHECKED = [
    ("地理營收逐季（北美／歐洲／亞太）", "未查：地理為揭露備註，不建模"),
    ("10-K 風險因子全文（AI 對業務代表人數的敘述）", "未查完：只讀競爭、Salesforce 平台、第三方基礎設施相關段落"),
    ("現金稅率橋（OBBBA 加速扣除 R&D 資本化）", "未做：10-Q 載 OBBBA 會降低本年度現金稅，金額公司無法估計"),
]

if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_veeva.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(F)
    print(f"facts_veeva.csv：{len(F)} 列")
