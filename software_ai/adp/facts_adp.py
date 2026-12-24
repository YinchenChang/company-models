# ADP（Automatic Data Processing）事實總帳：每個數字一列（指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
# 本檔由 adp_inputs.py（In 頁輸入與 Hist 頁歷史）自動展開成列，再加 KPI、事件與賣方對照列；
# 本檔是 data/facts_adp.csv 的單一來源（改數字只改 data/inputs/in.csv 或 adp_inputs.py 的 HIST）。
# 金額：百萬美元（US$M）；股數百萬股；每股 US$（會計年度截止 6 月 30 日）。擷取日 2026-12-21（SEC EDGAR 原文以 curl 取得；StockAnalysis、Yahoo、美國財政部以網頁擷取）。
# 用法：python3 software_ai/adp/facts_adp.py   → 寫 data/facts_adp.csv
import csv
import datetime as dt
import os
import re

import adp_inputs as HI

HERE = os.path.dirname(os.path.abspath(__file__))
ASOF = "2026-12-21"
SRC = {
    "K26": (HI.K26.split("（")[0], "ADP 10-K FY2026（截至 2026-06-30）"),
    "K25": (HI.K25.split("（")[0], "ADP 10-K FY2025（截至 2025-06-30）"),
    "Q1Q": (HI.Q1Q.split("（")[0], "ADP 10-Q Q1 FY2027（截至 2026-09-30）"),
    "Q1PR": (HI.Q1PR.split("（")[0], "8-K 附件 99 Q1 FY2027 新聞稿（2026-10-28）"),
    "Q4PR": (HI.Q4PR.split("（")[0], "8-K 附件 99 Q4／FY2026 新聞稿（2026-07-29）"),
    "Q4PR25": (HI.Q4PR25.split("（")[0], "8-K 附件 99 Q4／FY2025 新聞稿（2025-07-30）"),
    "ZEN": (HI.ZEN.split("（")[0], "8-K 附件 99.1：完成收購 ZenBusiness（2026-11-19）"),
    "DIVPR": (HI.DIVPR.split("（")[0], "ADP 股利調升新聞稿（2026-11-11）"),
    "SAS": ("https://stockanalysis.com/stocks/adp/statistics/", "StockAnalysis ADP statistics（頁面 2026-12-05；β）"),
    "SAF": ("https://stockanalysis.com/stocks/adp/forecast/", "StockAnalysis ADP forecast（頁面 2026-12-19；賣方目標價與共識）"),
    "SAFP": ("https://stockanalysis.com/stocks/payx/forecast/ 等四頁（payx、payc、wday、intu）", "StockAnalysis 同業 forecast 頁（2026-12-21 擷取；營收預估）"),
    "UST": ("https://home.treasury.gov/resource-center/data-chart-center/interest-rates/daily-treasury-rates.csv/2026/all?type=daily_treasury_yield_curve", "美國財政部 Daily Treasury Par Yield Curve Rates（10 Yr，2026-12-18）"),
    "RELJ": (HI.RELJ, "相對倍數歷史工具輸出（software_ai/data/tools/relmult_hist.py）"),
    "PSJ": (HI.PSJ, "同業 P/S 工具輸出（software_ai/data/tools/peer_ps_current.py）"),
    "TKS": ("software_ai/adp/data/tokenomics_snapshot_v22.5.json", "Tokenomics v22.5 快照（AI供應鏈）"),
}
V, I, A, AS, D = "Verified", "Interested-party", "Analogy", "Assumed", "Derived"
INC_CO = "公司自訂指標／調整後口徑或管理層說法，傾向呈現成長與獲利改善；定義可變更"
INC_SELL = "賣方預估與目標價；賣方有評等與投行業務關係"
F = []   # 事實列


def f(metric, val, unit, period, basis, src, tag, inc="", asof=ASOF):
    if tag == I and not inc:
        inc = INC_CO
    F.append([metric, val, unit, period, basis, src, asof, tag, inc if tag == I else ""])


def src_of(text):
    return re.sub(r"\s+", " ", str(text)).replace("\n", " ")


# ---------------- Hist：歷史財報（FY、季；US$M） ----------------
_PRS = {"24": HI.Q4PR25, "25": HI.Q4PR25, "26": HI.Q4PR, "q426": HI.Q4PR, "q126": HI.Q1PR, "q127": HI.Q1PR}
for key, lab, vals, tag, tmpl in HI.HIST:
    for suf, plab, v in zip(HI.HSUF, HI.HLAB, vals):
        if v is None or isinstance(v, str) or suf not in _PRS:
            continue
        unit = "US$" if "EPS" in lab else ("百萬股" if "百萬股" in lab else ("比率" if key in ("yld", "ppc") else "US$B" if key == "bal" else "千人" if key == "wse" else "US$M"))
        basis = "公司調整後口徑或 KPI" if tag == I else "GAAP；公司報表口徑"
        src = HI.K26 if key in ("fhcpeo", "seg_es", "seg_peo") and suf in ("24", "25", "26") else _PRS[suf]
        f(lab, v, unit, plab, basis, f"{src}｜損益表／現金流量表／調節表／分部附註", tag)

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

# ---------------- KPI、事件與對照 ----------------
f("客戶數與受薪者", "約 110 萬家客戶、約 4,200 萬名受薪者", "文字", "FY2026", "全球", f"{HI.K26}｜Item 1", V)
f("員工", 67000, "人", "2026-06-30", "約數", f"{HI.K26}｜Item 1", V)
f("雇主服務新簽約（bookings）", 2200, "US$M", "FY2026", "+6%", f"{HI.Q4PR}｜Highlights", I)
f("雇主服務客戶留存率", 0.921, "比率", "FY2026", "", f"{HI.Q4PR}｜Highlights", I)
f("客戶資金利率敏感度", 21, "US$M", "FY2027", "利率每變動 25bp 的稅前影響約 2,100 萬美元（只算短期部分約 1,000 萬）", f"{HI.Q4PR}｜FY2027 展望", I)
f("FY2027 指引（2026-10-28）", "營收約 +6%；調整後 EBIT 利益率 +70–90bp；調整後有效稅率約 23%；調整後 EPS +10–12%；雇主服務營收約 +6%、每客戶受薪人數約 1%；PEO 營收 +5–7%（不含代收付 +3–5%）、WSE 約 +2%；客戶資金利息 15.9–16.1 億、餘額 +4–5%、收益率約 3.8%", "文字", "FY2027", "", f"{HI.Q1PR}｜Fiscal 2027 Outlook", I)
f("客戶資金新買入混合殖利率", 0.053, "比率", "FY2027 展望", "公司說明", f"{HI.Q1PR}｜Outlook", I)
f("客戶資金（Funds held for clients）", 44733.3, "US$M", "2026-09-30", "對應客戶資金義務 46,039.6；附買回 198.3", f"{HI.Q1Q}｜資產負債表", V)
f("回購授權", "60 億（2026-01）；2026-06-30 餘額 4,864", "US$M", "", "", f"{HI.K26}｜股東權益", V)
f("股利", "每季 1.90（+12%），連續第 52 年調升", "US$", "2026-11-11 宣告", "2027-01-01 發放", HI.DIVPR, V)
f("收購 ZenBusiness", "金額未揭露", "文字", "2026-11-19 完成", "中小企業設立與合規服務", HI.ZEN, V)
f("同業 P/S（中位）", HI.PP["peer_median_ps"], "倍", HI.PPD, f"{HI.PP_N} 家；市值（收盤×股數）÷最新 TTM 營收；逾期 {HI.PP['n_stale']} 家（{HI.PP_STALE}）", f"{SRC['PSJ'][0]}｜peer_median_ps", D)
f("ADP 現價日 P/S", HI.PP_OWN, "倍", HI.PPD, "市值 311.02×394.759＝122,778 ÷ 近四季營收 22,262.9；StockAnalysis 比率頁 Current 5.51 一致", f"{SRC['PSJ'][0]}｜own_ps", D)
f("相對倍數 geo_base（TTM）／ps_only／psg_only", f"{HI.RM['geo_base']:.4f}／{HI.RM['sens']['ps_only']:.4f}／{HI.RM['sens']['psg_only']:.4f}", "x", "窗口至 " + HI.RM_GEN, "TTM 成長比口徑；主模型用 geo_base（In 頁 rel_mult）", f"{SRC['RELJ'][0]}", D)
f("無風險利率（美國 10 年期）", 0.0498, "比率", "2026-12-18", "12-17 4.99%、12-16 4.90%", f"{SRC['UST'][0]}", V)
f("ADP 賣方共識營收年增 FY2027E／FY2028E", "6.09%／5.71%", "比率", "2026-12-19 頁面", "FY2027 23.28B；Revenue Next Year 24.61B（年度表 FY2028E 需付費）；只供 Sens 前瞻 PSG 案", f"{SRC['SAF'][0]}｜revenue forecast", I, INC_SELL)
f("Workday 賣方共識營收 FY2028E", "11.78B（+10.44%）", "US$B", "2026-12-21 擷取", "預估頁摘要；v0.2 起同業前瞻年增用本值（原用 FY2027E 11.67%）", f"{SRC['SAFP'][0]}", I, INC_SELL)
f("ADP 自身 P/S 近 18 季", f"最低 {HI.ADP_PS['min']:.2f}（{HI.ADP_PS['min_q']}）／中位 {HI.ADP_PS['median']:.3f}／最高 {HI.ADP_PS['max']:.2f}", "倍", "窗口至 " + HI.RM_GEN, "relmult_hist ps_series 的 company 欄", f"{SRC['RELJ'][0]}", D)
f("賣方平均目標價（對照）", 314.06, "US$", "2026-12-19 頁面", "20 位；Hold；只作對照", f"{SRC['SAF'][0]}｜price target", I, INC_SELL)

NOT_FOUND = [
    "Yahoo Finance β（統計頁顯示「--」）：β 只用 StockAnalysis 一個來源",
    "按受薪人數計價的營收占比（emp_sh 為 Assumed）",
    "ADP 受薪人口的行業與職務組成（白領比例 wc_sh 為 Assumed）",
    "客戶資金投資組合逐年到期表與每年重新定價比例（roll 為 Assumed）",
    "AI（ADP Assist、代理）的計價營收與使用量；每任務 token 與所用模型廠商",
    "ZenBusiness 收購金額與營收貢獻",
    "ADP Ventures 等策略性投資帳面值",
    "Q4 FY2026 單季現金流量表（Hist 頁 Q4 欄現金流列）",
    "FY2028 指引與管理層中期利益率目標（FY2027 之後）",
    "Paylocity、TriNet、Insperity、Dayforce 的現價（不在共用收盤檔，未列入同業）",
]
INDISTINGUISHABLE = [
    "雇主服務核心營收年增（FY2026 6.2%→Q1 FY2027 4.8%）中，新客戶、價格、加購、留存與每客戶受薪人數各占多少：公司只揭露合計與整數百分比的 KPI，分不出來",
    "每客戶受薪人數年增 1–2% 中，AI 對白領人數的影響與一般景氣的影響：分不出來（repl_* 為 Assumed）",
    "客戶資金收益率上升（FY2024 2.9%→Q1 FY2027 3.6%）中，舊債到期再投資與組合延長的貢獻：分不出來",
    "相對倍數 PSG 成長比用 TTM 或前瞻哪一個較可信：主模型用 relmult_hist 同口徑（TTM），Sens 列前瞻 PSG 版（ADP 賣方共識）",
]
UNCHECKED = [
    ("國際營收逐季", "未查：地理為揭露備註，不建模"),
    ("10-K 風險因子全文（AI 對就業的敘述）", "未查完：只讀競爭、客戶資金與利率相關段落"),
    ("現金稅率橋", "未做"),
]

if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_adp.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(F)
    print(f"facts_adp.csv：{len(F)} 列")
