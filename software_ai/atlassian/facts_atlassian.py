# Atlassian（TEAM）事實總帳：每個數字一列（指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
# 本檔由 team_inputs.py（In 頁輸入與 Hist 頁歷史）自動展開成列，再加 KPI、併購、Data Center 退場時程與賣方對照列；
# 本檔是 data/facts_atlassian.csv、data/research_atlassian.md 的單一來源（改數字只改 team_inputs.py）。
# 金額：百萬美元（US$M）；股數百萬股；每股 US$。擷取日 2026-12-07（EDGAR 原件以 WebFetch 讀取，摘要轉述，數字已逐項與恆等式核對）。
# 用法：python3 software_ai/atlassian/facts_atlassian.py   → 寫 data/facts_atlassian.csv
import csv
import datetime as dt
import os
import re

import team_inputs as HI

HERE = os.path.dirname(os.path.abspath(__file__))
ASOF = "2026-12-07"
E = HI.E
SRC = {
    "K26": (E + "000165037226000036/team-20260630.htm", "Atlassian 10-K FY2026（截至 2026-06-30）"),
    "Q1Q": (E + "000165037226000054/team-20260930.htm", "Atlassian 10-Q FY2027 第 1 季（截至 2026-09-30）"),
    "Q1PR": (E + "000165037226000049/ex991q1fy27.htm", "8-K 附件 FY2027 第 1 季新聞稿（2026-11-05）"),
    "Q4PR": (E + "000165037226000031/ex991q4fy26.htm", "8-K 附件 FY2026 第 4 季新聞稿（2026-08-06）"),
    "Q3PR": (E + "000165037226000024/ex991q3fy26.htm", "8-K 附件 FY2026 第 3 季新聞稿"),
    "Q2PR": (E + "000165037226000008/ex991q2fy26.htm", "8-K 附件 FY2026 第 2 季新聞稿"),
    "Q1PR26": (E + "000165037225000064/ex991q1fy26.htm", "8-K 附件 FY2026 第 1 季新聞稿（2025-10-30）"),
    "Q4PR25": (E + "000165037225000028/ex991q4fy25.htm", "8-K 附件 FY2025 第 4 季新聞稿（2025-08-07）"),
    "TRANS": (HI.TRANS.split("（")[0], "FY2027 第 1 季電話會議逐字稿（Interested-party）"),
    "SAS": ("https://stockanalysis.com/stocks/team/statistics/", "StockAnalysis TEAM statistics 與 forecast（β、賣方目標價、營收與 EPS 共識）"),
    "YHB": ("https://finance.yahoo.com/quote/TEAM/key-statistics/", "Yahoo Finance TEAM key statistics（β；頁面為 2026-10-23 快取）"),
    "RELJ": (HI.RELJ, "相對倍數歷史工具輸出（software_ai/data/tools/relmult_hist.py）"),
    "PSJ": (HI.PSJ, "同業 P/S 工具輸出（software_ai/data/tools/peer_ps_current.py）"),
    "TKS": ("software_ai/atlassian/data/tokenomics_snapshot_v22.5.json", "Tokenomics v22.5 快照（AI供應鏈）"),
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


# ---------------- Hist：歷史財報（FY、季；US$M） ----------------
for key, lab, vals, tag in HI.HIST:
    for suf, plab, v in zip(HI.HSUF, HI.HLAB, vals):
        if v is None or v in ("sum", "rem") or (isinstance(v, str) and v.startswith("=")):
            continue
        per_src = "10-K FY2026 三年報表" if suf in ("24", "25", "26") else "FY2027 第 1 季 10-Q／8-K 新聞稿（含 FY2026 各季對照欄）"
        unit_ = "百萬股" if "股數" in lab else ("US$" if "EPS" in lab else "US$M")
        f(lab, v, unit_, plab, "GAAP；公司報表口徑" if "非 GAAP" not in lab else "公司非 GAAP 口徑",
          f"{HI.K26 if suf in ('24', '25', '26') else HI.Q1PR}｜{per_src}", tag)

# ---------------- In 頁輸入（每鍵一列；基準值） ----------------
for it in HI.INP:
    if it[0] == HI.SEC:
        continue
    key, lab, unit, lo, base, hi, tag, src, note, inc = it[:10]
    if key == "sh_eps0":       # 與 sh_wd 同值（256.85；Hist 稀釋加權股數 Q1'27 亦同），不重複列
        continue
    if isinstance(base, str) and base.startswith("="):
        val = base
    elif isinstance(base, dt.datetime):
        val = base.strftime("%Y-%m-%d")
    else:
        val = base
    rng = "" if (lo is None and hi is None) else f"；區間 {lo}～{hi}"
    f(f"In：{lab}（{key}）", val, unit, "見項目", f"{(note or '')[:200]}{rng}", src_of(src), tag, inc or "")

# ---------------- KPI 與事件（文字列） ----------------
f("Data Center 退場時程", "2026 年 3 月起不賣給新客戶；2028 年 3 月停止既有客戶定期授權與擴增；2029 年 3 月終止維護與支援（有限例外）", "文字", "公告 2025-09-08", "10-K 第 1 項與 1A；Server 已無銷售", f"{HI.K26}｜Item 1／1A", V)
f("併購：The Browser Company（已交割）", 488.3, "US$M", "2025-10-20", "已入 FY2026 報表與模型", f"{HI.Q1Q}｜企業合併附註", V)
f("併購：DX（已交割）", 720.4, "US$M", "2025-11-10", "已入 FY2026 報表與模型", f"{HI.Q1Q}｜企業合併附註", V)
f("訂閱 ARR", 6606, "US$M", "2026-06-30", "年增約 23%（公司揭露）", f"{HI.Q4PR}｜KPI", I)
f("剩餘履約義務 RPO", 4746, "US$M", "2026-09-30", "公司稱約 47 億美元；約 65% 在 12 個月內（2026-06-30 口徑）", f"{HI.Q1Q}｜附註", I)
f("客戶數（約）", 350000, "戶", "FY2026", "公司稱逾 35 萬家客戶", f"{HI.TRANS}｜管理層說明", I)
f("Cloud ARR 逾 1 萬美元客戶數", 55913, "戶", "2026-03-31", "FY2026 第 3 季；FY2025 第 4 季為 51,978", f"{HI.Q3PR}｜KPI", I)
f("全職員工", 13301, "人", "2026-06-30", "10-K；FY2026 第 3 季縮編約 10%", f"{HI.K26}｜Item 1", V)
f("淨營收留存率", "遠高於 120（無精確值）", "文字", "FY2027 第 1 季", "管理層說法", f"{HI.TRANS}｜管理層說明", I)
f("Rovo 方案與使用", "Premium、Enterprise 方案含 Rovo，不另收費；企業 Cloud 客戶逾 87% 使用；FY2026 第 2 季月活躍用戶逾 500 萬", "文字", "FY2027 第 1 季", "管理層說法；無 Rovo 營收或額度單價揭露", f"{HI.TRANS}｜管理層說明", I)
f("用量計價（UBP）", "2026 年 12 月初起強制執行；公司稱 FY2027 不假設有意義的 UBP 營收", "文字", "FY2027", "管理層說法", f"{HI.TRANS}｜管理層說明", I)
f("買回授權餘額", 1900, "US$M", "2026-06-30", "約 19 億美元；FY2026 買回約 19.1 百萬股、約 18 億美元", f"{HI.K26}｜權益附註", V)
f("同業 P/S（中位；G14）", HI.PP["peer_median_ps"], "倍", HI.PPD, f"{HI.PP_N} 家；市值（收盤×股數）÷最新 TTM 營收；逾期 {HI.PP['n_stale']} 家；資料庫最近一季中位 {HI.PP['db_last_quarter']['median']:.2f}", f"{HI.PSJ}", D)
f("相對倍數 geo_base／ps_only／psg_only", f"{HI.RM['geo_base']:.4f}／{HI.RM['sens']['ps_only']:.4f}／{HI.RM['sens']['psg_only']:.4f}", "x", f"{HI._RMJ['window']['first']} 至 {HI._RMJ['window']['last']}", f"P/S 與 PSG 兩讀數相差 {HI.RM['divergence']:.1%}；方法 {HI.RM_METHOD}", f"{HI.RELJ}", D)
f("公司財測：FY2027 股票薪酬占營收", 0.189, "%", "FY2027", "non-GAAP 對 GAAP 營業利益率調節項；第 2 季 19.8%", f"{HI.Q1PR}｜財測調節表", I)
f("賣方平均目標價（對照）", 218.48, "US$", "2026-12-06 頁面標示", "34 位；只作對照", f"{SRC['SAS'][0]}｜analyst price targets", I, INC_SELL)

NOT_FOUND = [
    "Rovo 或 AI 額度的營收、單價與每任務價格（公司未揭露；本模型以區間 Assumed）",
    "席位（seats）數、每席位年費、淨營收留存率精確值（公司只稱『遠高於 120』）、客戶席位被 AI 取代的量化證據",
    "Cloud 營收中按席位計價的占比（公司未揭露；seat_sh 為 Assumed）",
    "Data Center 逐年退場營收與客戶遷移到 Cloud 的比例（公司只給 2028／2029 年 3 月時程與 3 年後 1.75 倍的客戶雲端支出說法）",
    "各季 non-GAAP 毛利、Q2–Q4 FY2026 與 Q1 FY2026 的完整現金流量表（本版只取得全年、Q1 FY2027 與部分季數字；未取得的格以『未找到』標示）",
    "利息收入與其他收入（淨額）明細（int_y 為區間 Assumed）",
    "RSA（2026-09-30 流通 1.346671 百萬股）已含於流通股數：資產負債表括號 Class A 158,022,970 股減權益變動表 156,676 千股≈1.347 百萬（Derived）；未見 PSU 或選擇權（附註摘要未載）",
    "FY2026 稅款（現金稅）逐項與 NOL 使用時點（現金稅率橋）",
    "FY2023 與更早年度（本版 Hist 起於 FY2024）",
    "每任務 token 量（公司未揭露；以 Tokenomics 工作負載類比，標 Analogy）",
    "賣方 FY2027 第 2 季以後共識的更新版（取得的預測頁日期為 2026-11-19，已逾期）",
]
INDISTINGUISHABLE = [
    "Cloud 年增 30.6%（FY2027 第 1 季）中，有機成長、併購（The Browser Company、DX）貢獻與 Data Center 遷移貢獻的拆分：公司只稱遷移貢獻約中到高個位數百分點（Interested-party），併購營收未揭露，分不出來",
    "FY2027 第 1 季 Data Center 營收年增 4.8% 與公司指引全年約 −16% 的落差：公司稱為 ASC 606 提前認列（約 33 百萬美元），是否屬時點差而非需求，現有證據分不出來",
    "FY2026 非 GAAP 營業利益率 30.4%（FY2025 為 24.7%）的上升中，約 10% 人力縮編與重組節省、規模經濟與指引低估各占多少：只有一次縮編，分不出來（inc_m 斜率因而標為承重 Assumed）",
    "席位被 AI 取代（生產力提高）與軟體產出增加使席位需求增加兩方向的淨值：無席位數或留存率揭露，分不出來（repl_A／B／C 為情境設定）",
    "相對倍數 P/S 讀數與 PSG 讀數哪一個較可信：差距見 README；TEAM 成長含併購與遷移貢獻，分不出來（取幾何平均並在 Sens 列兩單讀數）",
]
UNCHECKED = [
    ("分部地理營收（Americas／EMEA／APAC）", "未查：地理為揭露備註，不建模；缺少數字：各區營收"),
    ("客戶集中度與前十大客戶占比", "未查：缺少數字：前十大客戶營收占比"),
    ("第二來源 β 的頻率與基準指數", "未查：兩來源（StockAnalysis、Yahoo）皆未載頻率"),
    ("現金稅率橋（原則第 10 節第 40 條）", "未做：缺少數字：現金稅 vs 帳列稅差異（遞延稅資產使用）"),
]

if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_atlassian.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(F)
    print(f"facts_atlassian.csv：{len(F)} 列")
