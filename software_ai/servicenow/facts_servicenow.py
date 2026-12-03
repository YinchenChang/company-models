# ServiceNow（NOW）事實總帳：每個數字一列（指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
# 本檔由 now_inputs.py（In 頁輸入與 Hist 頁歷史）自動展開成列，再加 KPI、併購、股票分割與賣方對照列；
# 本檔是 data/facts_servicenow.csv、data/research_servicenow.md 的單一來源（改數字只改 now_inputs.py）。
# 金額：百萬美元（US$M）；股數百萬股；每股 US$（均已依 2025-12-17 的 5 對 1 股票分割重編）。擷取日 2026-11-28（G14 市場輸入列為 2026-12-03）。
# 用法：python3 software_ai/servicenow/facts_servicenow.py   → 寫 data/facts_servicenow.csv
import csv
import datetime as dt
import os
import re

import now_inputs as HI

HERE = os.path.dirname(os.path.abspath(__file__))
ASOF = "2026-11-28"
E = HI.E
SRC = {
    "K25": (E + "000137371526000007/now-20251231.htm", "ServiceNow 10-K FY2025"),
    "Q3Q": (E + "000137371526000096/now-20260930.htm", "ServiceNow 10-Q 2026Q3"),
    "Q3PR": (E + "000137371526000092/erq3fy26.htm", "8-K 附件 Q3 2026 新聞稿（2026-10-28）"),
    "Q2PR": (E + "000137371526000072/erq2fy26.htm", "8-K 附件 Q2 2026 新聞稿（2026-07-22）"),
    "Q4PR": (HI.Q4PR.split("（")[0], "Q4／FY2025 新聞稿（2026-01-28）"),
    "SAS": ("https://stockanalysis.com/stocks/now/statistics/", "StockAnalysis NOW statistics（檢查日 2026-11-28；β、賣方目標價）"),
    "RELJ": (HI.RELJ, "相對倍數歷史工具輸出（software_ai/data/tools/relmult_hist.py）"),
    "PSJ": (HI.PSJ, "同業 P/S 工具輸出（software_ai/data/tools/peer_ps_current.py）"),
    "TKS": ("software_ai/servicenow/data/tokenomics_snapshot_v22.0.json", "Tokenomics v22.0 快照（AI供應鏈）"),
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
        per_src = "10-K FY2025 三年報表" if suf in ("23", "24", "25") else "Q3 2026 10-Q／新聞稿（Q1–Q3 2026 與 2025 對照欄）"
        f(lab, v, "US$M" if "EPS" not in lab else "US$", plab, "GAAP；公司報表口徑" if "非 GAAP" not in lab else "公司非 GAAP 口徑",
          f"{HI.K25 if suf in ('23', '24', '25') else HI.Q3PR}｜{per_src}", tag if tag != I else I)

# ---------------- In 頁輸入（每鍵一列；基準值） ----------------
G14_KEYS = {"data_date", "px_date", "px", "rf", "rf_date", "psp_crm", "psp_wday", "psp_adbe", "psp_intu", "psp_sap", "psp_team", "psp_hubs", "ps_peer", "ps_peer_date",
            "ps_peer_db", "now_ps_now", "rel_mult", "rm_ps", "rm_psg"}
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
      asof="2026-12-03" if key in G14_KEYS else ASOF)

# ---------------- KPI 與事件（文字列） ----------------
f("客戶數（約）", 8700, "戶", "FY2025 年底", "10-K Item 1：約 8,700 家客戶", f"{HI.K25}｜Item 1", I)
f("續約率", 0.98, "比率", "FY2025", "公司揭露訂閱續約率 98%", f"{HI.K25}｜Item 7", I)
f("cRPO", 13650, "US$M", "2026-09-30", "年增 20.5%（固定匯率）；Q4 指引年增 18.5%", f"{HI.Q3PR}｜KPI", I)
f("RPO", 29700, "US$M", "2026-09-30", "剩餘履約義務合計", f"{HI.Q3Q}｜附註", V)
f("年約定價值逾 500 萬美元客戶數", 680, "戶", "2026-09-30", "公司揭露", f"{HI.Q3PR}｜KPI", I)
f("AI（Now Assist 等）年淨新增 ACV 目標", 1700, "US$M", "FY2026", "目標由 10 億調至 15 億（5 月）再調至 17 億；公司目標，非實績", f"{HI.Q3PR}｜管理層說明", I)
f("全職員工", 29187, "人", "FY2025 年底", "10-K", f"{HI.K25}｜Item 1", V)
f("股票分割", "5 對 1", "文字", "2025-12-17 生效", "FY2025 年報與 2026 年報表均已依分割重編；本模型全部每股數字為分割後", f"{HI.Q3Q}｜附註", V)
f("併購：Moveworks（已交割）", 2407, "US$M", "2025-12-15 交割", "已入 2026 報表與模型", f"{HI.Q3Q}｜企業合併附註", V)
f("併購：Veza（已交割）", 1200, "US$M", "2026-03-02 交割", "約 12 億美元；已入模型", f"{HI.Q3Q}｜企業合併附註", V)
f("併購：Armis（已交割）", 7600, "US$M", "2026-04-20 交割", "約 76 億美元現金；營收貢獻未揭露；已入模型", f"{HI.Q3Q}｜企業合併附註", V)
f("未交割併購", "未找到", "文字", "2026-11-28", "10-Q 與新聞稿未見待交割併購；依工作單 G10 未交割者不入模型", f"{HI.Q3Q}｜後續事項", V)
f("債務本金（票據 5,500＋商業本票 2,100）", 7600, "US$M", "2026-09-30", "循環信貸 30 億美元未動用", f"{HI.Q3Q}｜債務附註", V)
f("營業租賃負債", 891, "US$M", "2026-09-30", "未計入債務（租金費用已在營業費用內）", f"{HI.Q3Q}｜租賃附註", V)
f("買回授權餘額", 4200, "US$M", "2026-09-30", "約 42 億美元", f"{HI.Q3Q}｜權益附註", V)
f("同業 P/S（中位；G14）", HI.PP["peer_median_ps"], "倍", HI.PPD, f"{HI.PP_N} 家；市值（收盤×股數）÷最新 TTM 營收；逾期 {HI.PP['n_stale']} 家；v0.1 為 3.69（2026-11-13 至 11-27 混合價格日）；部分同業 TTM 營收落後一季，P/S 略偏高", f"{SRC['PSJ'][0]}｜groups.all.peer_median_ps；股數與 TTM 營收 software_ai/data/px/peer_fundamentals_{HI.PXD}.csv", D, asof="2026-12-03")
f("季度實績查核（G14）", "截至 2026-12-02 無新季度實績", "文字", "Q3 2026 為最近實績季", "最近實績季 Q3 2026（期末 2026-09-30；10-Q 與 8-K 新聞稿 2026-10-28）；EDGAR 申報清單（data.sec.gov submissions，WebFetch 讀取）於 2026-10-28 後只有 Form 4、Form 144；Q4 2026 期末 2026-12-31 晚於 2026-12-02，不可能已公布", "https://data.sec.gov/submissions/CIK0001373715.json｜filings.recent", V, asof="2026-12-03")
f("相對倍數 geo_base／ps_only／psg_only", f"{HI.RM['geo_base']:.4f}／{HI.RM['sens']['ps_only']:.4f}／{HI.RM['sens']['psg_only']:.4f}", "x", "2021-12-31 至 2026-09-30", f"P/S 與 PSG 兩讀數相差 {HI.RM['divergence']:.1%}（未達 30% 旗標；方法 {HI.RM_METHOD[:2]}，生成日 {HI.RM_GEN}；NOW 數值與 v0.1 相同）", f"{SRC['RELJ'][0]}｜sens", D)
f("賣方平均目標價（對照）", 154.88, "US$", "2026-11-28 查閱", "49 位；只作對照", f"{SRC['SAS'][0]}｜analyst price targets", I, INC_SELL)

NOT_FOUND = [
    "10-Q 封面日期股數（以 2026-09-30 資產負債表股數 1,037.917 百萬代）",
    "績效型 PRSU（2.5 百萬）的達標機率與支付率（10-Q 只載 0–250% 範圍；基準不計入，Sens 高案以 100% 計入）",
    "RSU 預期沒收率（10-Q 未載；基準 0，高案 15%）",
    "席位（seats）數、每席位年費、淨營收留存率、客戶席位被 AI 取代的量化證據（公司只揭露續約率 98%）",
    "Now Assist／AI 產品的營收或 ACV 實績（只有年淨新增 ACV 目標 17 億美元，屬公司目標）；Assist pack 單價與每任務價格",
    "每任務 token 量（公司未揭露；以 Tokenomics 工作負載類比，標 Analogy）",
    "Armis 的營收與利潤貢獻（未揭露；2027 年初的未滿年效應折入 g_up_27）",
    "Q4 2026 併購整合費用與資遣的實際金額（Q4 財報預計 2027-01 下旬；基準取近三季平均 107）",
    "FY2026、FY2027 賣方營收與 EPS 共識（取得的預測頁為 2026-02，不採用；僅有賣方平均目標價 154.88）",
    "FY2027 以後管理層利益率目標（未見新指引）",
    "同業前瞻 P/E 的分母口徑（本版 Comparable 主腿為 P/S，P/E 不使用）",
    "Beta 的第二來源日期（Yahoo 頁面無日期）",
    "FY2021–FY2022 非 GAAP 營業利益與年底員工數（本代理未取得該兩年年報；FY2021–FY2022 僅有營收三列）",
]
INDISTINGUISHABLE = [
    "cRPO 年增 20.5% 與訂閱營收年增中，有機成長與 Armis、Moveworks、Veza 併購貢獻的拆分：併購營收未揭露，分不出來（模型把未滿年效應折入 g_up_27）",
    "訂閱毛利率 Q3 74%（去年同期 80%）下降中，內嵌 AI 推論成本、併購無形資產攤銷與第三方雲端成本各占多少：10-Q 只列科目變動，分不出來",
    "2026-10-28 財報後股價下跌約 17% 反映席位被 AI 取代的疑慮還是估值壓縮：現有證據分不出來（相對倍數取歷史幾何平均，不下賭注）",
    "相對倍數 P/S 讀數 1.65 與 PSG 讀數 1.87 哪一個較可信：差 13%（方法 v2，成長比 1.67 取 2026-06-30 季 7 家同業計），且 NOW 成長含 Moveworks、Veza、Armis 併購貢獻（營收貢獻未揭露，有機成長分不出來），分不出來（取幾何平均並在 Sens 列兩單讀數）",
]
UNCHECKED = [
    ("分部地理營收（Americas／Europe／APAC）逐季", "未查：地理為揭露備註，不建模；缺少數字：各區營收"),
    ("客戶集中度與前十大客戶占比", "未查：缺少數字：前十大客戶營收占比"),
    ("SBC 稀釋（RSU 期末餘額）的季度軌跡", "未查：缺少數字：2026-12-31 預期未歸屬 RSU"),
    ("現金稅率橋（原則第 10 節第 40 條）", "未做：缺少數字：現金稅 vs 帳列稅差異（遞延稅資產使用）"),
]

if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_servicenow.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(F)
    print(f"facts_servicenow.csv：{len(F)} 列")
