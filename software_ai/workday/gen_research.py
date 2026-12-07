#!/usr/bin/env python3
"""由 facts_workday.py 與 workday_inputs.py 產生 data/research_workday.md（研究包；數字不手改，改 workday_inputs.py 或 facts_workday.py 後重跑）。"""
import os

import facts_workday as F
import workday_inputs as HI

H = {r[0]: r for r in HI.HIST}
L = []
a = L.append


def yr(k, i):
    return H[k][2][i]


def row(name, k, fmt="{:,.0f}", cols=(0, 1, 2)):
    return "| " + name + " | " + " | ".join(fmt.format(yr(k, i)) for i in cols) + " |"


ltm = lambda k: yr(k, 5) + yr(k, 4)
a("# Workday（WDAY）研究包（2026-12-07；AI 軟體應用 Project；S 原型的員工數計價變體；人資 HCM 次產業）")
a("")
a("> 金額 US$M；股數百萬股；每股美元；會計年度截止 1 月 31 日（FY2027＝2026-02-01 至 2027-01-31）；逐列出處見 `facts_workday.csv`（9 欄：指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。主來源為 SEC EDGAR 原文（10-K FY2026、10-Q Q3 FY2027、8-K 附件 99.1 新聞稿）；擷取工具為 WebFetch，部分頁面為其快取副本（擷取時間不一定等於 2026-12-07）。")
a("")
a("## (1) 一句話公司描述")
a("Workday 提供雲端人資（HCM）與財務管理軟體，並以 AI 代理（Agent System of Record、自有代理、Sana、Paradox 招募）擴張到人員、資金與代理管理；客戶逾 11,500 家組織、含逾 65% 的財星 500 大（Q3 FY2027 新聞稿）。訂閱費「largely based on the size of our customers' employee headcount」（10-K FY2026）：客戶員工數乘每員工年費，是本模型的核心結構。")
a("")
a("## (2) 官方分部與固定產品線")
a("- 官方分部：**單一應報導分部**（10-K FY2026；主要營運決策者為執行長）。10-Q 載無單一客戶逾 10% 營收。")
a("- 官方營收線：Subscription services（訂閱服務）、Professional services（專業服務）。地理為揭露備註，不是分部，不建模。")
a("- 產品線（無分部營收揭露）：HCM、財務（含 Adaptive）、Spend、招募（Paradox）、AI 平台與代理（Sana、Pipedream、Flowise）。")
a("")
a("## (3) 營收：3 個會計年度＋近 4 季（含對帳列）")
a("| 項目（US$M） | FY2024 | FY2025 | FY2026 |")
a("|---|---|---|---|")
for n, k in (("訂閱服務營收", "sub"), ("專業服務營收", "ps"), ("營收合計", "rev")):
    a(row(n, k))
a("| 對帳：訂閱＋專業服務 − 營收合計 | " + " | ".join(f"{yr('sub', i) + yr('ps', i) - yr('rev', i):.0f}" for i in range(3)) + " |")
a("")
a("| 項目（US$M） | Q4 FY2026 | Q1 FY2027 | Q2 FY2027 | Q3 FY2027 |")
a("|---|---|---|---|---|")
for lab, k in (("訂閱服務營收", "sub"), ("專業服務營收", "ps"), ("營收合計", "rev")):
    v = H[k][2]
    a(f"| {lab} | {v[5]:,} | {v[7]:,} | {v[8]:,} | {v[9]:,} |")
a("| 對帳：訂閱＋專業服務 − 營收合計 | " + " | ".join(f"{H['sub'][2][i] + H['ps'][2][i] - H['rev'][2][i]}" for i in (5, 7, 8, 9)) + " |")
a("")
a("季加總與 9M 合計的 1 百萬美元四捨五入差（營收 7,896 對 7,897、訂閱 7,357 對 7,358、營業利益 980 對 979）不調整；Hist 頁 9M 欄用公司 9M 合計。訂閱營收年增：Q1 14.3%、Q2 13.9%、Q3 12.8%（Derived）。")
a("")
a("## (4) 計價與 KPI")
a("| KPI | 數值 | 期間 | 標記 |")
a("|---|---|---|---|")
for t in [("總營收留存率（gross revenue retention）", "約 97%", "2026-01-31 與 2026-10-31", "Interested-party"),
          ("12 個月訂閱 backlog", "9,216（年增 12.3%；Q2 14.2%、Q1 15.5%、FY2026 年底 15.8%）", "2026-10-31", "Interested-party"),
          ("總訂閱 backlog", "27,548（年增 6.1%；Q2 8.0%、Q1 10.9%、FY2026 年底 12.2%）", "2026-10-31", "Interested-party"),
          ("客戶組織數", "逾 11,500", "2026-10-31", "Interested-party"), ("全職員工", "21,070", "2026-01-31", "Verified"),
          ("計價基礎", "客戶員工數（10-K：『largely based on the size of our customers' employee headcount』）", "FY2026 10-K", "Verified")]:
    a("| " + " | ".join(t) + " |")
a("來源誘因：backlog、客戶數與留存率為公司自訂指標，定義可變更；backlog 含併購（Paradox、Sana）。**客戶員工數、每員工年費與淨營收留存率未找到。**")
a("")
a("## (5) AI 相關揭露")
for t in [
    "價格：Flex Credits 為『a new subscription-based flexible pricing model for certain AI solutions and platform capabilities』（10-K FY2026，Verified）；**未找到**單價、用量與營收。Agent System of Record 於 Q1 FY2027 一般可用（新聞稿）；Illuminate 在所取得的 10-K、10-Q 文字中**未找到**。本模型以每任務 0.50 美元（區間 0.25–1.00）作量級類比（Analogy，取自 HubSpot 公開每解決任務價）。",
    "用量與新增 ACV（Interested-party）：Q3 FY2027 AI 產品新增 ACV 近 1.5 億美元，為去年同期 3 倍以上；逾 2,200 個核心客戶至少購買一項 AI 產品；Q2 AI 占新增 ACV 逾 25%、逾 5,500 個客戶使用至少一項自有代理；FY2026 平台 17 億次 AI 動作。AI 產品營收**未找到**，本模型以 FY2027 AI 用量營收 120（區間 40–300，Assumed）。",
    "成本（Verified，10-Q）：訂閱服務成本 9M 年增 16.4%（營收 +13.7%），GAAP 訂閱毛利率 9M 82.4%（上年 82.8%，Derived）；2026-10 簽 19 億美元五年第三方託管基礎設施採購承諾。內嵌 AI 推論成本占比未揭露，**分不出來**。",
    "每任務 token：公司未揭露，以 Tokenomics v22.5 工作負載為類比（Analogy）。",
    "客戶員工數減少：10-K 風險因子只泛稱客戶『reductions in force』可能影響續約與訂閱營收，未連結 AI（Verified）；量化證據**未找到**，只有總營收留存率約 97% 與 backlog 年增下滑兩項間接證據。",
]:
    a("- " + t)
a("")
a("## (6) 利潤率、人力與股票薪酬（US$M）")
a("| 項目 | FY2024 | FY2025 | FY2026 |")
a("|---|---|---|---|")
for n, k in (("營業利益（GAAP）", "oi"), ("非 GAAP 營業利益（公司口徑）", "ngoi"), ("股票薪酬（現金流量表）", "sbc"), ("折舊與攤銷", "da"), ("營業現金流", "cfo"), ("資本支出", "ppe")):
    a(row(n, k))
a("| 非 GAAP 營業利益率 | " + " | ".join(f"{yr('ngoi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| SBC 占營收 | " + " | ".join(f"{yr('sbc', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| GAAP 營業利益率 | " + " | ".join(f"{yr('oi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("")
a(f"近四季（Q4 FY2026＋9M FY2027）：營收 {ltm('rev'):,.0f}、非 GAAP 營業利益 {ltm('ngoi'):,.0f}（{ltm('ngoi') / ltm('rev'):.1%}）、SBC {ltm('sbc'):,.0f}（{ltm('sbc') / ltm('rev'):.1%}）。**歷史規模經濟（工作單 G3.1）**：非 GAAP 營業利益率 24.0%→25.9%→29.6%→近四季 31.2%；模型以 FY2024→FY2026 增量利益率（47.2%）延伸，**但同期有三次裁員（2025-02 約 7.5%、2026-02 約 2%、2026-09 約 2%），斜率可能含不可持續的一次性節省**，低案為利益率持平（31.2%）。SBC 占營收逐年下降（19.5%→18.0%→17.0%→近四季 16.3%），模型依 FY2024→FY2026 增量斜率 9.2% 延伸，FY2033 約 13.6%；若持平於近四季則 16.3%（高於 G13 門檻 15%）。")
a("")
a("## (7) 市場共識（Interested-party；賣方有評等與投行業務關係）")
a("| 項目 | 數值 | 分析師數 | 日期 | 來源 |")
a("|---|---|---|---|---|")
a("| 平均目標價 | 201.66（Buy） | 42 | 2026-11-29 查閱 | StockAnalysis |")
a("| FY2027、FY2028 營收與 EPS 共識 | **未找到** | — | — | 頁面只列三年營收成長 10.63%、EPS 成長 17.61% |")
a("")
a("## (7a) 市場輸入（2026-12-07 建置時讀共用資料檔）")
a("| 項目 | 數值 | 來源檔 |")
a("|---|---|---|")
a(f"| 現價 | {F.HI.PXC['close']:.2f}（{F.HI.PXC['date']}） | data/px/closes_{F.HI.PXD}.csv |")
a(f"| 無風險利率 | {F.HI.PXR['value']:.2%}（{F.HI.PXR['date']}） | data/market_params_{F.HI.PXD}.json |")
a(f"| 同業中位 P/S（{F.HI.PP_N} 家） | {F.HI.PP['peer_median_ps']:.2f}（{F.HI.PPD}；逾期 {F.HI.PP['n_stale']} 家） | data/relmult_hist/out/{F.HI.PPF} |")
a(f"| 相對倍數 geo_base | {F.HI.RM['geo_base']:.4f}（方法 {F.HI.RM_METHOD[:2]}） | data/relmult_hist/out/workday.json |")
a("")
a("季度實績：最近實績季為 Q3 FY2027（期末 2026-10-31；10-Q 與 8-K 新聞稿 2026-11-24）；Q4 FY2027 期末 2027-01-31，晚於今日。")
a("")
a("## (8) 多空各 3 點（含出處）")
a("**多方**")
for t in ["非 GAAP 營業利益率 FY2024 24.0%→近四季 31.2%，Q4 指引 31.7%（Q3 新聞稿；非 GAAP 為 Interested-party）。", "AI 新增 ACV 近 1.5 億美元／季、為去年同期 3 倍以上；逾 2,200 個核心客戶購買 AI 產品（Q3 新聞稿；Interested-party）。", "FY2027 營業現金流 9M 1,950（年增 17%）、自由現金流 1,767；回購 9M 3,674（Q3 新聞稿與 10-Q；Verified）。"]:
    a("- " + t)
a("**空方**")
for t in ["12 個月訂閱 backlog 年增由 15.8% 降到 12.3%，總 backlog 年增由 12.2% 降到 6.1%；訂閱營收年增由 14.3%（Q1）降到 12.8%（Q3），Q4 指引 10%（新聞稿；Interested-party）。", "訂閱費按客戶員工數計價，客戶減少雇用直接縮小計價基礎；公司自身兩年內三次裁員（約 7.5%、2%、2%；10-Q 重組附註，Verified）。", "股票薪酬占營收約 16%，費用化後 GAAP 營業利益率近四季約 11%；9M 回購 3,674 超過自由現金流 1,767，以發債（2026-10 發行 25 億）與現金支應（10-Q；Verified）。"]:
    a("- " + t)
a("")
a("## (9) 未找到清單")
for t in F.NOT_FOUND:
    a("- " + t)
a("")
a("## (9a) 分不出來清單（有數字但現有證據分不出原因或歸屬）")
for t in F.INDISTINGUISHABLE:
    a("- " + t)
a("")
a("## (9b) 未查項目與缺少的數字")
for t, n in F.UNCHECKED:
    a(f"- {t}：{n}")
a("")
a("## (10) 量測事實與自訂假設分列（高不確定性預估工作原則）")
a("**量測事實（Verified／Derived，取自原文與算術）：** 財報三表與調節表數字（Hist 頁）、債務 5,500 與票面、RSU＋PSU 20.075 百萬、流通股約 238 百萬、購入無形資產攤銷表 576、備註 backlog 與留存率、SBC 占營收逐年（19.5／18.0／17.0／16.3%）、非 GAAP 營業利益率逐年、近四季營運資金與自由現金流、訂閱營收年增。")
a("**公司說法（Interested-party，只作對照）：** 指引（Q4 訂閱 2,600、非 GAAP 利益率 31.7%、FY2027 訂閱 9,958）、AI 新增 ACV 與客戶數、backlog、賣方目標價。")
a("**自訂假設（Assumed／Analogy，一律帶區間）：** 客戶員工數計價占比 seat_sh（60／80／95%）、員工數減少率 repl_A／B／C（0.5／1.5／3.0%）、核心訂閱年增 g_up_28／g_up_33、AI 用量營收 ai_rev_27（40／120／300）、每任務單價 price_0（0.25／0.50／1.00）、每任務 token 倍數 ctx_m（2／6／20）、增量利益率 inc_m（31.2%／47.2%／55%）、SBC 增量率 sbc_inc、稅率（21／25／30%）、Q4 年增、β 區間（±0.3）。")
open(os.path.join(F.HERE, "data", "research_workday.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")
print("research_workday.md", len(L), "行")
