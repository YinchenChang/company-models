#!/usr/bin/env python3
"""由 facts_atlassian.py 與 team_inputs.py 產生 data/research_atlassian.md（研究包；數字不手改，改 team_inputs.py 或 facts_atlassian.py 後重跑）。"""
import os

import facts_atlassian as F
import team_inputs as HI

H = {r[0]: r for r in HI.HIST}
L = []
a = L.append


def yr(k, i):
    return H[k][2][i]


def row(name, k, fmt="{:,.1f}", cols=(0, 1, 2)):
    return "| " + name + " | " + " | ".join(fmt.format(yr(k, i)) for i in cols) + " |"


a("# Atlassian（TEAM）研究包（2026-12-07；AI 軟體應用 Project；原型 S：席位＋用量混合；「開發工具與 DevOps（DEV）」次產業第一個樣板）")
a("")
a("> 金額 US$M；股數百萬股；每股美元；會計年度 7 月 1 日至 6 月 30 日（FY2026＝2025-07-01 至 2026-06-30）；逐列出處見 `facts_atlassian.csv`（9 欄：指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。EDGAR 原件以 WebFetch 讀取（摘要轉述，數字已逐項與恆等式核對：營收線加總＝營收、non-GAAP 與 GAAP 營業利益差＝SBC＋攤銷＋重組）。標記：Verified／Interested-party／Analogy／Assumed／Derived。")
a("")
a("## (1) 一句話公司描述")
a("Atlassian 以 Jira、Confluence、Jira Service Management、Loom 與 Rovo（AI 助理與代理）等產品提供團隊協作與開發工具，以席位（使用者）分級訂閱計價為主，部署方式分 Cloud、Data Center（自行部署）與已終止銷售的 Server，另有 Marketplace 應用市集分成（10-K FY2026；Verified）。")
a("")
a("## (2) 官方分部與固定產品線")
a("- 官方分部：單一營運分部（10-K；本研究包未逐字摘錄分部附註，列入未查）。官方營收線依部署方式：Cloud、Data Center、Server（FY2024 止）、Marketplace 與其他。")
a("- Data Center 退場：2026 年 3 月起不賣給新客戶；2028 年 3 月停止既有客戶定期授權與擴增；2029 年 3 月終止維護與支援（有限例外）；公告日 2025-09-08（10-K；Verified）。")
a("")
a("## (3) 營收線（US$M）")
a("| 項目 | FY2024 | FY2025 | FY2026 |")
a("|---|---|---|---|")
for n, k in (("Cloud", "cloud"), ("Data Center", "dc"), ("Server", "srv"), ("Marketplace 與其他", "mkt"), ("營收合計", "rev")):
    a(row(n, k))
a("")
a("FY2027 第 1 季（2026-09-30；2026-11-05 公布）：營收 1,772.150（Cloud 1,302.462、Data Center 390.706、Marketplace 與其他 78.982）；Cloud 年增 30.6%、Data Center 年增 4.8%（公司稱優於指引約 33 百萬美元來自 ASC 606 提前認列，Interested-party）。")
a("")
a("## (4) AI 如何進入產品與計價（Interested-party 為主）")
for t in [
    "Rovo 已含於 Premium、Enterprise 方案，不另收費；逾 87% 企業 Cloud 客戶使用；月活躍用戶 FY2026 第 2 季逾 500 萬（逐字稿；Interested-party）。",
    "用量計價（UBP）2026 年 12 月初起強制執行；公司稱 FY2027 不假設有意義的 UBP 營收（逐字稿；Interested-party）。**未找到** Rovo 營收、額度單價與每任務價格；本模型以 `ai_rev_27`（0／20／100）、`price_0`（0.10／0.25／0.50）為 Assumed 區間。",
    "agentic 自動化年增 9 倍、MCP 每日 1,500 萬次工具呼叫（逐字稿；Interested-party；非計價任務）。",
    "席位被取代：淨營收留存率只稱『遠高於 120』；席位數未揭露；AI 寫程式一方面降低每團隊席位（生產力提高），另一方面增加軟體產出與工單、協作量，兩方向的淨值**分不出來**（情境 A／B／C 取代率 0.5%／1.5%／4.0%，Assumed）。",
    "每任務 token：公司未揭露，以 Tokenomics v22.5 工作負載為類比（Analogy）。",
]:
    a("- " + t)
a("")
a("## (5) 利潤率、人力與股票薪酬（US$M）")
a("| 項目 | FY2024 | FY2025 | FY2026 |")
a("|---|---|---|---|")
for n, k in (("營業利益（GAAP）", "oi"), ("非 GAAP 營業利益（公司口徑）", "ngoi"), ("股票薪酬（現金流量表）", "sbc"), ("營業現金流", "cfo"), ("購置不動產與設備", "ppe")):
    a(row(n, k))
a("| 非 GAAP 營業利益率 | " + " | ".join(f"{yr('ngoi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| SBC 占營收 | " + " | ".join(f"{yr('sbc', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| GAAP 營業利益率 | " + " | ".join(f"{yr('oi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("")
a("近四季（Q2–Q4 FY2026＋Q1 FY2027）：營收 6,911.9、非 GAAP 營業利益 2,249.6（32.5%）、SBC 1,611.9（23.3%）。FY2026 第 3 季重組 223.8（全年 279.5；人力縮編約 10%）。**歷史規模經濟（工作單 G3.1）**：non-GAAP 營業利益率 23.3%→24.7%→30.4%，增量利益率 FY2024→FY2026 斜率 44.4%（低 31.9%、高 52.3%），FY2026 受縮編節省影響，是否持續分不出來。")
a("")
a("## (6) 市場共識（Interested-party；賣方有評等與投行業務關係）")
a("| 項目 | 數值 | 分析師數 | 日期 | 來源 |")
a("|---|---|---|---|---|")
a("| 平均目標價 | 218.48 | 34 | 頁面標示 2026-12-06 | StockAnalysis |")
a("| FY2027 營收共識 | 7,490（年增 14.0%） | 32 | 頁面標示 2026-11-19（已逾期） | StockAnalysis 預測頁 |")
a("| FY2027 non-GAAP EPS 共識 | 5.48 | — | 同上 | 同上 |")
a(f"現價 {HI.PXC['close']:.2f}（{HI.PXC['date']}；`data/px/closes_{HI.PXD}.csv`）。")
a("")
a("## (7) 公司指引（Interested-party，只作對照）")
a("| 項目 | 2026-11-05（Q1 FY2027） | 2026-08-06（Q4 FY2026） |")
a("|---|---|---|")
a("| FY2027 總營收年增 | 約 13.75% | 約 13.0% |")
a("| FY2027 Cloud／Data Center／Marketplace 年增 | 約 26%／−16%／15% | 約 25.5%／−17%／12% |")
a("| FY2027 non-GAAP 營業利益率 | 約 25.5% | 約 25.0% |")
a("| FY2027 GAAP 營業利益率 | 約 5.0% | 約 4.5% |")
a("| 下一季（Q2 FY2027）營收 | 1,825–1,835；non-GAAP 營業利益率約 26% | — |")
a("前次第 1 季指引為營收 1,705–1,715、non-GAAP 營業利益率約 28.5%，實績 1,772.15 與 32.5%：指引偏低一次（單一樣本）。")
a("")
a("## (8) 多空各 3 點（含出處）")
a("**多方**")
for t in ["Cloud 年增 FY2026 27.9%、FY2027 第 1 季 30.6%（8-K；Verified）；訂閱 ARR 66.06 億美元年增約 23%（Interested-party）。", "non-GAAP 營業利益率 FY2024 23.3%→FY2026 30.4%、近四季 32.5%（8-K；Interested-party 口徑）。", "Rovo 已含於高階方案、逾 87% 企業 Cloud 客戶使用，用量計價 2026 年 12 月起執行（逐字稿；Interested-party）。"]:
    a("- " + t)
a("**空方**")
for t in ["股票薪酬占營收近四季約 23%、FY2027 指引 18.9%（現金流量表口徑），費用化後 GAAP 利益率僅約 0–5%；收斂只有 2 家同業類比（G13）。", "Data Center 營收 FY2026 1,830.9（占 28%）將在 2029 年 3 月前退場，遷移到 Cloud 的比例未揭露。", "AI 寫程式降低每團隊席位的疑慮：無席位數或留存率揭露，淨值方向分不出來。"]:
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
a("- 單一分部的 10-K 附註逐字：未查（本研究包以 10-K 營收分解為準）。")
a("")
a("## 附：工作單 G2／G3 落實對照（詳見 README.md）")
a("見 `README.md` 的「G2 共通必修十條逐條」。")
open(os.path.join(F.HERE, "data", "research_atlassian.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")
print("research_atlassian.md", len(L), "行")
