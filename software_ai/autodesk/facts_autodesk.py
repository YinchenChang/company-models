# Autodesk（ADSK）事實總帳：每個數字一列（指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。
# 本檔由 autodesk_inputs.py（In 頁輸入與 Hist 頁歷史）自動展開成列，再加 KPI、競爭、AI 定價與賣方對照列；
# 本檔是 data/facts_autodesk.csv、data/research_autodesk.md 的單一來源（改數字只改 data/inputs/in.csv 或 autodesk_inputs.py 的 HIST）。
# 金額：百萬美元（US$M）；股數百萬股；每股 US$（會計年度截止 1 月 31 日）。擷取日 2026-12-21（SEC EDGAR 原文以 curl 取得；StockAnalysis、Yahoo、美國財政部以 WebFetch）。
# 用法：python3 software_ai/autodesk/facts_autodesk.py   → 寫 data/facts_autodesk.csv
import csv
import datetime as dt
import os
import re

import autodesk_inputs as HI

HERE = os.path.dirname(os.path.abspath(__file__))
ASOF = "2026-12-21"
SRC = {
    "K26": (HI.K26.split("（")[0], "Autodesk 10-K FY2026（截至 2026-01-31）"),
    "Q3Q": (HI.Q3Q.split("（")[0], "Autodesk 10-Q Q3 FY2027（截至 2026-10-31）"),
    "Q3PR": (HI.Q3PR.split("（")[0], "8-K 附件 99.1 Q3 FY2027 新聞稿（2026-11-24）"),
    "Q2PR": (HI.Q2PR.split("（")[0], "8-K 附件 99.1 Q2 FY2027 新聞稿"),
    "Q1PR": (HI.Q1PR.split("（")[0], "8-K 附件 99.1 Q1 FY2027 新聞稿"),
    "Q4PR": (HI.Q4PR.split("（")[0], "8-K 附件 99.1 Q4／FY2026 新聞稿"),
    "XBRL": ("https://data.sec.gov/api/xbrl/companyfacts/CIK0000769397.json", "SEC XBRL companyfacts（CIK 769397；FY2024–FY2027 各期損益與現金流）"),
    "CALL": ("", "Q3 FY2027 法說會逐字稿（2026-11-24；管理層說法）"),
    "SAS": (HI.SAS.split("（")[0], "StockAnalysis ADSK statistics（頁面 2026-12-05；β、賣方目標價）"),
    "SAF": (HI.SAF.split("（")[0], "StockAnalysis ADSK forecast（頁面 2026-11-18；賣方營收共識）"),
    "YHS": (HI.YHS.split("（")[0], "Yahoo Finance ADSK key statistics（2026-10-23 存檔；β）"),
    "UST": ("https://home.treasury.gov/resource-center/data-chart-center/interest-rates/daily-treasury-rates.csv/2026/all?type=daily_treasury_yield_curve", "美國財政部 Daily Treasury Par Yield Curve Rates（10 Yr）"),
    "RELJ": (HI.RELJ, "相對倍數歷史工具輸出（software_ai/data/tools/relmult_hist.py）"),
    "PSJ": (HI.PSJ, "同業 P/S 工具輸出（software_ai/data/tools/peer_ps_current.py）"),
    "TKS": ("software_ai/autodesk/data/tokenomics_snapshot_v22.5.json", "Tokenomics v22.5 快照（AI供應鏈）"),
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
_PRS = {"24": HI.K26 + "／SEC XBRL", "25": HI.K26 + "／SEC XBRL", "26": HI.Q4PR + "／10-K", "q426": HI.Q4PR + "（全年減 9M）", "9m26": HI.Q3PR, "9m27": HI.Q3PR, "q127": HI.Q1PR, "q227": HI.Q2PR, "q327": HI.Q3PR}
for key, lab, vals, tag in HI.HIST:
    for suf, plab, v in zip(HI.HSUF, HI.HLAB, vals):
        if v is None or v == "sum" or (isinstance(v, str)):
            continue
        unit = "US$" if "EPS" in lab else ("百萬股" if "百萬股" in lab else ("人" if key == "emp" else ("比率" if key == "direct" else "US$M")))
        basis = "公司非 GAAP 口徑" if "非 GAAP" in lab else "GAAP；公司報表口徑"
        note = "（單季現金流為累計值相減）" if key in ("cfo", "da", "sbc", "ppe", "nwc") and suf in ("q227", "q327", "q426") else ("（產品家族新口徑換算，Derived）" if key in ("aec", "acad", "mfg", "ps", "sub") and suf in ("24", "25", "26", "q426", "q127", "q227") else "")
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
C = SRC["CALL"][1]
f("產品家族舊口徑（AECO／AutoCAD 與 LT／MFG／M&E／其他）", "2,580／1,462／1,063／295／97", "US$M", "FY2024", "FY2025 2,937／1,572／1,189／315／118；FY2026 3,583／1,787／1,379／332／125", f"{HI.K26}｜產品家族營收表", V)
f("產品家族舊口徑（季）", "Q4 FY2026 975／478／381／90／33；Q1 FY2027 970／474／367／86；Q2 FY2027 1,029／500／385／92", "US$M", "季", "舊『其他』Q1、Q2 以總營收差額推得 37、40（Derived）", f"{HI.Q4PR}／{HI.Q1PR}／{HI.Q2PR}", V)
f("產品家族新口徑重分類（9M FY2026）", "AEC 2、AutoCAD 42、MFG 8、其他產品 40（舊『其他』92）", "US$M", "9M FY2026", "新口徑 9M FY2026 AEC 2,610、AutoCAD 1,351、MFG 1,006、其他產品 282 對舊口徑加總推得（Derived）", f"{HI.Q3PR}｜產品家族表", D)
f("開票（billings）", 2070, "US$M", "Q3 FY2027", "年增 12%；FY2027 指引 8,600–8,650；FY2026 7,771", f"{HI.Q3PR}", I)
f("RPO／cRPO", "7,592／5,302", "US$M", "2026-10-31", "RPO 年增 3%（多年期折扣減少拖累）、cRPO 年增 10%", f"{HI.Q3Q}｜營收認列附註", V)
f("NR3（淨營收留存率）", "100–110% 區間上緣", "文字", "Q3 FY2027", "固定匯率；公司只給區間", f"{HI.Q3PR}", I)
f("經常性營收占比", 0.97, "比率", "Q3 FY2027", "", f"{HI.Q3PR}", I)
f("NTM 對營收年增的影響", "FY2027 全年約 +1.5pt（Q1 約 +3.5pt；Q3、Q4 無）；FY2028 上半年轉為逆風", "文字", "FY2027–FY2028", "對營業利益金額與自由現金流大致中性；非 GAAP 營業利益率 FY2027 約 1pt 逆風", C, I)
f("NTM：Q4 FY2026 墊高", "營收約 107、開票約 185", "US$M", "Q4 FY2026", "", f"{HI.Q4PR}／Q4 FY2026 法說會", I)
f("直接營收占比／TD Synnex 占比", "FY2025 42%／33%；FY2026 63%／14%", "比率", "FY2025–FY2026", "FY2024 TD Synnex 39%", f"{HI.K26}｜Item 7", V)
f("MaintainX 併購", 3538, "US$M", "2026-08-03 交割", "淨現金支出；商譽 3,120、開發技術 262（5 年）、客戶關係 216（10 年）；Q1 營收貢獻約 33（法說會說法）", f"{HI.Q3Q}｜併購附註", V)
f("債務", "優先票據 3,500＋商業本票 1,000", "US$M", "2026-10-31", "票面 2.40%–5.65%；商業本票 4.30%；循環信用額度 20 億未動用", f"{HI.Q3Q}｜借款附註", V)
f("策略性投資", 392, "US$M", "2026-10-31", "2026-11 出售一筆，價款 286（第四季入帳）", f"{HI.Q3Q}", V)
f("回購", 1251, "US$M", "9M FY2027", "6 百萬股，均價 226.03；Q3 2 百萬股、均價 228.93；授權餘額 12.3 億＋50 億", f"{HI.Q3Q}", V)
f("FY2027 指引（Q3 更新）", "營收 8,360–8,375；開票 8,600–8,650；非 GAAP 營業利益率 39.2–39.3%；GAAP EPS 9.98–10.35；非 GAAP EPS 12.70–12.76；自由現金流 2,725–2,750", "US$M", "FY2027", "Q4：營收 2,220–2,235、非 GAAP EPS 3.21–3.26；含 Q4 稅務準備迴轉 1.63 億", f"{HI.Q3PR}｜Financial Outlook", I)
f("FY2029 非 GAAP 營業利益率目標", 0.41, "比率", "FY2029", "Q3 FY2027 重申", f"{HI.Q4PR}／{C}", I)
f("SBC 占營收", "FY2027 約 9%（FY2026 約 11%）", "文字", "FY2027", "", C, I)
f("AI：Fusion 限制條件統計", "380 萬", "次", "Q3 FY2027", "使用量指標；AI 營收未揭露；尚未對無頭代理自動化收費", C, I)
f("員工", 14300, "人", "2026-01-31", "", f"{HI.K26}｜Item 1", V)
f("同業 P/S（中位；G14）", HI.PP["peer_median_ps"], "倍", HI.PPD, f"{HI.PP_N} 家；市值（收盤×股數）÷最新 TTM 營收；逾期 {HI.PP['n_stale']} 家（{HI.PP_STALE}）", f"{SRC['PSJ'][0]}｜groups.all.peer_median_ps", D)
f("ADSK 現價日 P/S", HI.PP_OWN, "倍", HI.PPD, "市值 222.76×208＝46,334 ÷ 近四季營收 8,097；StockAnalysis 比率頁 Current 5.72 一致", f"{SRC['PSJ'][0]}｜own_ps", D)
f("相對倍數 ps_only／psg 歷史中位／前瞻 PSG／幾何平均", f"{HI.RM['sens']['ps_only']:.4f}／{HI.RM['psg_stats']['median']:.4f}／{HI.PSG_FWD:.4f}／{HI.RM_FWD:.4f}", "x", "窗口至 " + HI.RM_GEN, f"工具原方法 geo_base {HI.RM['geo_base']:.4f}（TTM 成長比 {HI.GR['value']:.3f}）", f"{SRC['RELJ'][0]}", D)
f("無風險利率（美國 10 年期）", 0.0498, "比率", "2026-12-18", "12-17 4.99%、12-16 4.90%", f"{SRC['UST'][0]}", V)
f("賣方平均目標價（對照）", 307.69, "US$", "2026-12-05 頁面", "36 位；預測頁 2026-11-18 平均 309.6、中位 310、低 215、高 375；只作對照", f"{SRC['SAS'][0]}｜analyst price targets", I, INC_SELL)
f("賣方營收共識", "FY2027 8.32B（+15.53%）、FY2028 9.24B（+10.99%）；EPS 12.61／14.20", "US$M", "2026-11-18 頁面", "", f"{SRC['SAF'][0]}", I, INC_SELL)

NOT_FOUND = [
    "AutoCAD 與 LT、AEC、MFG 的席位數與單價（公司只揭露營收；AI 席位侵蝕 repl_*、acad_exp 為 Assumed）",
    "AI 營收、AI 計價結構與採用率（ai_px、ad_* 為 Assumed；試過 10-Q、新聞稿與 Q3 法說會）",
    "NTM 在 FY2028 的逆風幅度（管理層只說方向；ntm_28 為 Assumed）",
    "10-31 的未歸屬 RSU 與 PSU 餘額（10-Q 只列授予數；以 10-K 1-31 餘額近似）",
    "10-Q 更新後的無形資產攤銷預估表（am_28 以後以 10-K 表加 MaintainX 直線攤銷推得）",
    "產品家族新口徑的 FY2024、FY2025 數字（公司只重編 9M FY2026；以重分類比例換算）",
    "每任務 token 與所用模型廠商",
    "FY2028 指引（預計 2027-02 公布）",
    "Dassault Systèmes、Synopsys、Cadence 的同業 P/S（不在共用現價檔）",
]
INDISTINGUISHABLE = [
    "AutoCAD 與 LT 年增（9M 13.5%）中，NTM 總額認列、漲價、席位增減各占多少：公司只揭露合計與 NTM 總效果，分不出來",
    "AEC 年增（9M 18.9%）中，NTM、Forma／ACC 雲端成長與 Revit 漲價各占多少：分不出來",
    "無形資產攤銷：FY2026 非 GAAP 調節 139 與 9M 損益表 113＋Q4 34＝147 差 8：分不出來（Hist 頁 am 列）",
    "Q1 FY2027 非 GAAP 營業利益：EPS 調節推得 764（39.5%），公司列 39%：差異來自四捨五入或調節項口徑，分不出來",
]
UNCHECKED = [
    ("地理營收逐季", "未查：地理為揭露備註，不建模"),
    ("10-K 風險因子全文（AI 對製圖需求的敘述）", "未查完：只讀競爭、通路、NTM 相關段落"),
    ("現金稅率橋", "未做"),
]

if __name__ == "__main__":
    out = os.path.join(HERE, "data", "facts_autodesk.csv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["指標", "數值", "單位", "期間", "口徑", "出處", "擷取日", "標記", "來源誘因"])
        w.writerows(F)
    print(f"facts_autodesk.csv：{len(F)} 列")
