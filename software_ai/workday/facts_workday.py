# Workday（WDAY）事實總帳：每個數字一列（指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
# 本檔由 workday_inputs.py（In 頁輸入與 Hist 頁歷史）自動展開成列，再加 KPI、併購、股票分割與賣方對照列；
# 本檔是 data/facts_workday.csv、data/research_workday.md 的單一來源（改數字只改 workday_inputs.py）。
# 金額：百萬美元（US$M）；股數百萬股；每股 US$（會計年度截止 1 月 31 日）。擷取日 2026-12-07（WebFetch 讀取 SEC EDGAR 原文；部分頁面為快取副本，擷取時間見研究包）。
# 用法：python3 software_ai/workday/facts_workday.py   → 寫 data/facts_workday.csv
import csv
import datetime as dt
import os
import re

import workday_inputs as HI

HERE = os.path.dirname(os.path.abspath(__file__))
ASOF = "2026-12-07"
E = HI.E
SRC = {
    "K26": (HI.K26.split("（")[0], "Workday 10-K FY2026（截至 2026-01-31）"),
    "Q3Q": (HI.Q3Q.split("（")[0], "Workday 10-Q Q3 FY2027（截至 2026-10-31）"),
    "Q3PR": (HI.Q3PR.split("（")[0], "8-K 附件 99.1 Q3 FY2027 新聞稿（2026-11-24）"),
    "Q2PR": (HI.Q2PR.split("（")[0], "8-K 附件 99.1 Q2 FY2027 新聞稿"),
    "Q1PR": (HI.Q1PR.split("（")[0], "8-K 附件 99.1 Q1 FY2027 新聞稿"),
    "Q4PR": (HI.Q4PR.split("（")[0], "8-K 附件 99.1 Q4／FY2026 新聞稿（2026-02-24）"),
    "Q4PR25": (HI.Q4PR25.split("（")[0], "8-K 附件 99.1 Q4／FY2025 新聞稿（2025-02-25）"),
    "SAS": ("https://stockanalysis.com/stocks/wday/statistics/", "StockAnalysis WDAY statistics（檢查日 2026-11-29；β、賣方目標價）"),
    "RELJ": (HI.RELJ, "相對倍數歷史工具輸出（software_ai/data/tools/relmult_hist.py）"),
    "PSJ": (HI.PSJ, "同業 P/S 工具輸出（software_ai/data/tools/peer_ps_current.py）"),
    "TKS": ("software_ai/workday/data/tokenomics_snapshot_v22.5.json", "Tokenomics v22.5 快照（AI供應鏈）"),
}
V, I, A, AS, D = "Verified", "Interested-party", "Analogy", "Assumed", "Derived"
INC_CO = "公司自訂指標／非 GAAP 口徑或管理層說法，傾向呈現成長與獲利改善；定義可變更"
INC_SELL = "賣方預估與目標價；賣方有評等與投行業務關係"
INC_MKT = "資料商頁面，單一來源或未標示日期／口徑"
F = []   # 事實列


def f(metric, val, unit, period, basis, src, tag, inc="", asof=ASOF):
    if tag == I and not inc:
        inc = INC_CO
    F.append([metric, val, unit, period, basis, src, asof, tag, inc if tag == I else ""])


def src_of(text):
    """把 In 頁來源欄（文字含網址與括號說明）標準化成『網址｜文件｜位置』。"""
    return re.sub(r"\s+", " ", str(text)).replace("\n", " ")


# ---------------- Hist：歷史財報（FY、9M、季；US$M） ----------------
for key, lab, vals, tag in HI.HIST:
    for suf, plab, v in zip(HI.HSUF, HI.HLAB, vals):
        if v is None or v == "sum":
            continue
        per_src = "Q4 FY2025／FY2026 新聞稿（FY2024–FY2026 年度與 Q4）" if suf in ("24", "25", "26", "q426") else "Q1–Q3 FY2027 新聞稿與 10-Q（含上年對照欄；9M FY2026＝FY2026 減 Q4 驗證）"
        f(lab, v, ("百萬股" if "百萬股" in lab else "US$M") if "EPS" not in lab else "US$", plab, "GAAP；公司報表口徑" if "非 GAAP" not in lab else "公司非 GAAP 口徑",
          f"{HI.Q4PR if suf in ('24', '25', '26', 'q426') else HI.Q3PR}｜{per_src}", tag if tag != I else I)

# ---------------- In 頁輸入（每鍵一列；基準值） ----------------
G14_KEYS = {"data_date", "px_date", "px", "rf", "rf_date", "psp_crm", "psp_now", "psp_adbe", "psp_intu", "psp_sap", "psp_team", "psp_hubs", "ps_peer", "ps_peer_date",
            "ps_peer_db", "wday_ps_now", "rel_mult", "rm_ps", "rm_psg"}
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
    f(f"In：{lab}（{key}）", val, unit, "見項目", f"{(note or '')[:200]}{rng}", src_of(src), tag, inc or "",
      asof="2026-12-07")


# ---------------- KPI 與事件（文字列） ----------------
f("總營收留存率（gross revenue retention）", 0.97, "比率", "2026-01-31 與 2026-10-31", "約 97%（10-K FY2026 與 10-Q Q3 FY2027 均載）", f"{HI.K26}｜Item 7；{HI.Q3Q}｜MD&A", V)
f("客戶組織數", 11500, "戶", "2026-10-31", "『more than 11,500』；財星 500 大逾 65%", f"{HI.Q3PR}｜新聞稿文字", I)
f("12 個月訂閱營收 backlog", 9216, "US$M", "2026-10-31", "年增 12.3%（Q2 14.2%、Q1 15.5%、FY2026 年底 15.8%）", f"{HI.Q3PR}｜Backlog", I)
f("總訂閱營收 backlog", 27548, "US$M", "2026-10-31", "年增 6.1%（Q2 8.0%、Q1 10.9%、FY2026 年底 12.2%；10-Q 載預計 12 個月認列約 9.2B、24 個月約 16.2B）", f"{HI.Q3PR}｜Backlog；{HI.Q3Q}｜附註", I)
f("AI 產品新增 ACV（Q3 FY2027）", 150, "US$M", "Q3 FY2027", "『nearly $150 million』，為去年同期 3 倍以上；超過 2,200 個核心客戶至少購買一項 AI 產品（較上季增近 25%）", f"{HI.Q3PR}｜新聞稿文字", I)
f("AI 占新增 ACV（Q2 FY2027）", 0.25, "比率", "Q2 FY2027", "『more than 25% of our new ACV』；逾 5,500 個客戶使用至少一項自有代理（執行長）", f"{HI.Q2PR}｜新聞稿文字", I)
f("AI 動作次數（FY2026）", 1700, "百萬次", "FY2026", "公司稱平台全年 17 億次 AI 動作（非計價任務）", f"{HI.Q4PR}｜新聞稿文字", I)
f("訂閱定價基礎", "客戶員工數", "文字", "FY2026 10-K", "『our subscription-based model is largely based on the size of our customers\\' employee headcount』；訂閱營收由『number of workers at each customer』驅動", f"{HI.K26}｜Item 1A／Item 7", V)
f("Flex Credits", "彈性訂閱定價", "文字", "FY2026 10-K", "『a new subscription-based flexible pricing model for certain AI solutions and platform capabilities』；單價、用量、營收未揭露；Agent System of Record 於 Q1 FY2027 一般可用（新聞稿），定價未揭露", f"{HI.K26}｜Item 1；{HI.Q1PR}｜新聞稿文字", V)
f("Illuminate", "未找到", "文字", "FY2026 10-K、Q3 FY2027 10-Q", "所取得的 10-K 與 10-Q 頁面文字未見 Illuminate 定價敘述", f"{HI.K26}；{HI.Q3Q}", V)
f("全職員工", 21070, "人", "2026-01-31", "10-K：『over 21,000 employees in 36 countries』，總數 21,070", f"{HI.K26}｜Item 1", V)
f("重組：2026-09 計畫", 65, "US$M", "FY2027", "約 2% 員工數與辦公室減損；預估費用約 65，Q3 已認列 53（損益表重組列 51；10-Q 另載重組相關 SBC 9M 為 8），Q3 末負債 34", f"{HI.Q3Q}｜重組附註", V)
f("重組：2026-02 計畫與 2025-02 計畫", 135, "US$M", "FY2026", "2026-02 計畫約 2% 員工，FY2026 費用 135；2025-02 計畫約 7.5% 員工，合計費用 233", f"{HI.Q3Q}｜重組附註", V)
f("併購：Paradox、Sana、Pipedream、Flowise（FY2026 交割）", 2079, "US$M", "FY2026", "現金流量表『Business combinations, net of cash acquired』FY2026 合計 2,079；個別價格 10-K 未載（未找到）；商譽 5,229（FY2025 3,478）", f"{HI.K26}｜現金流量表；{HI.Q4PR}｜資產負債表", V)
f("併購：ConductorOne（評價日後）", 850, "US$M", "2026-11 交割", "『approximately $850 million』；營收、利益、攤銷未揭露；基準價值中性（acq_cash）", f"{HI.Q3Q}｜後續事項／併購附註", V)
f("購入無形資產攤銷表", 576, "US$M", "2026-10-31 餘額", "FY2027 剩餘 34、FY2028 132、FY2029 122、FY2030 106、FY2031 60、其後 122（合計 576，等於資產負債表帳面）；同頁另有 18 的小額表（口徑不同，未採）", f"{HI.Q3Q}｜無形資產附註", V)
f("優先債券", 5500, "US$M", "2026-10-31", "3.500% 2027 1,000；3.700% 2029 750；3.800% 2032 1,250；5.700% 2029 750；6.000% 2031 500；6.300% 2033 750；6.500% 2036 500；帳面 5,462（一年內到期 999）；2026-10 發行 25 億；循環信貸 15 億（2031）無提用", f"{HI.Q3Q}｜債務附註", V)
f("營業租賃負債", 739, "US$M", "2026-10-31", "流動 127＋非流動 612；未計入債務（租金費用已在營業費用內）", f"{HI.Q3PR}｜資產負債表", V)
f("第三方託管基礎設施採購承諾", 1900, "US$M", "2026-10", "不可取消，約 19 億美元、五年", f"{HI.Q3Q}｜承諾事項", V)
f("回購授權餘額", 3300, "US$M", "2026-10-31", "2026-08 授權 40 億；9M 回購 25.634 百萬股、3,657（現金流量表 3,674）；Q3 3.825 百萬股、750（均價 196.05）", f"{HI.Q3Q}｜權益附註", V)
f("所得稅：Q2 FY2027 稅務利益", 374, "US$M", "Q2 FY2027", "內部法人重組之智慧財產權移轉產生遞延稅資產 374；9M 所得稅為利益 79（一次性）；遞延稅資產 1,080（FY2026 年底 829）", f"{HI.Q3Q}｜所得稅附註", V)
f("SBC 依科目（Q3／9M FY2027）", 1300, "US$M", "9M FY2027", "成本—訂閱 121、成本—專業服務 84、產品開發 595、銷售行銷 270、一般行政 222、重組 8；Q3 合計 429", f"{HI.Q3Q}｜損益表附註（成本與費用表註 1）", V)
f("非 GAAP 調節：雇主薪資稅（SBC 相關）", 44, "US$M", "9M FY2027", "FY2026 62、Q4 FY2026 16；現金費用，不隨 SBC 收斂", f"{HI.Q3PR}；{HI.Q4PR}｜調節表", I)
f("未交割併購", "未找到", "文字", "2026-12-07", "所取得的 10-Q、新聞稿未見待交割併購（ConductorOne 已於 11 月交割）；依工作單 G10 未交割者不入模型", f"{HI.Q3Q}｜後續事項", V)
f("同業 P/S（中位；G14）", HI.PP["peer_median_ps"], "倍", HI.PPD, f"{HI.PP_N} 家；市值（收盤×股數）÷最新 TTM 營收；逾期 {HI.PP['n_stale']} 家", f"{SRC['PSJ'][0]}｜groups.all.peer_median_ps；股數與 TTM 營收 software_ai/data/px/peer_fundamentals_{HI.PXD}.csv", D, asof="2026-12-07")
f("季度實績查核", "最近實績季 Q3 FY2027", "文字", "2026-10-31", "10-Q 與 8-K 新聞稿 2026-11-24；Q4 FY2027 期末 2027-01-31，晚於今日，不可能已公布", f"{HI.Q3Q}", V, asof="2026-12-07")
f("相對倍數 geo_base／ps_only／psg_only", f"{HI.RM['geo_base']:.4f}／{HI.RM['sens']['ps_only']:.4f}／{HI.RM['sens']['psg_only']:.4f}", "x", "窗口至 " + HI.RM_GEN, f"P/S 與 PSG 兩讀數相差 {HI.RM['divergence']:.1%}（{'超過' if HI.RM['divergence_gt_30pct'] else '未達'} 30% 旗標；方法 {HI.RM_METHOD[:2]}，生成日 {HI.RM_GEN}）", f"{SRC['RELJ'][0]}｜sens", D)
f("賣方平均目標價（對照）", 201.66, "US$", "2026-11-29 查閱", "42 位；Buy；只作對照", f"{SRC['SAS'][0]}｜analyst price targets", I, INC_SELL)

NOT_FOUND = [
    "客戶員工數（under-contract 人數）、每員工年費與淨營收留存率：公司只揭露總營收留存率約 97%（基準的員工數減少率 repl_* 無量化證據）",
    "Flex Credits／AI 代理的單價、用量與營收；Agent System of Record 與 Illuminate 的定價（所取得的 10-K、10-Q 文字未見；AI 只有新增 ACV 與客戶數）",
    "每任務 token 量（公司未揭露；以 Tokenomics v22.5 工作負載類比，標 Analogy）",
    "選擇權流通數與履約價（10-K、10-Q 擷取頁未見；視為 0）",
    "PSU 的達標機率與支付率（10-Q 只載 PSU 與 RSU 合計及 9M 授予 73 千股；CEO 市場型 RSU 0.5 百萬只放 Sens）",
    "RSU 預期沒收率（10-Q 未載；基準 0，高案 15%）",
    "ConductorOne 的營收、利潤與攤銷；Paradox、Sana、Pipedream、Flowise 的個別購買價格與營收貢獻（10-K、10-Q 擷取頁未載）",
    "FY2025 的非 GAAP 稅率、現金稅率與期末遞延稅資產使用節奏（10-Q 只載遞延稅資產 1,080）",
    "FY2024 非 GAAP 稀釋 EPS、Q1／Q2 FY2027 非 GAAP 稀釋 EPS、9M FY2025 營運資金逐項（本代理未取得）",
    "FY2027／FY2028 賣方營收與 EPS 共識（StockAnalysis 頁面只列三年成長率 10.63%、EPS 17.61%，無逐年值）；管理層 FY2028 利益率目標（未見）",
    "11 月（評價日至 10-Q 封面日）回購金額（未揭露；影響股數與現金的時點一致性）",
    "Beta 的第二來源日期（Yahoo 頁面無明確資料日）",
    "FY2023 以前歷史欄（本模型 Hist 從 FY2024 起）",
]
INDISTINGUISHABLE = [
    "12 個月訂閱 backlog 年增由 15.8% 降到 12.3%（總 backlog 由 12.2% 降到 6.1%）中，AI 代理使客戶員工數減少、客戶續約縮減席位與併購（Paradox、Sana）貢獻遞減各占多少：公司不揭露客戶員工數，分不出來（基準的 repl_B 1.5% 為 Assumed）",
    "非 GAAP 營業利益率由 FY2025 25.9% 升到近四季 31.2% 中，裁員（2025-02 約 7.5%、2026-02 與 2026-09 各約 2%）一次性節省與可持續的規模經濟各占多少：現有證據分不出來（inc_m 取歷史斜率，低案為利益率持平）",
    "訂閱成本 9M 年增 16.4%（營收 +13.7%）中，AI 推論成本、併購無形資產攤銷與雲端成本各占多少：10-Q 只列科目變動，分不出來",
    "相對倍數 P/S 讀數與 PSG 讀數哪一個較可信：兩者相差約 3%（未達 30% 旗標），WDAY 成長含 FY2026 併購貢獻（營收貢獻未揭露），有機成長分不出來（取幾何平均並在 Sens 列兩單讀數）",
]
UNCHECKED = [
    ("分部地理營收（Americas／EMEA／APAC）逐季", "未查：地理為揭露備註，不建模；缺少數字：各區營收"),
    ("客戶集中度與前十大客戶占比", "未查：10-Q 載無單一客戶逾 10%；缺少數字：前十大客戶營收占比"),
    ("SBC 稀釋（RSU 期末餘額）的季度軌跡", "未查：缺少數字：2027-01-31 預期未歸屬 RSU"),
    ("現金稅率橋（原則第 10 節第 40 條）", "未做：缺少數字：現金稅 vs 帳列稅差異（遞延稅資產 1,080 的使用）"),
    ("10-K FY2026 風險因子後半段與 10-Q 風險因子（AI 對客戶員工數影響的敘述）", "未查：所取得的頁面只涵蓋前 30 萬字元內可見部分，風險因子後段未讀；缺少數字：無"),
]

if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_workday.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(F)
    print(f"facts_workday.csv：{len(F)} 列")
