#!/usr/bin/env python3
"""由 facts_servicenow.py 與 now_inputs.py 產生 data/research_servicenow.md（研究包；數字不手改，改 now_inputs.py 或 facts_servicenow.py 後重跑）。"""
import os

import facts_servicenow as F
import now_inputs as HI

H = {r[0]: r for r in HI.HIST}
L = []
a = L.append


def yr(k, i):
    return H[k][2][i]


def row(name, k, fmt="{:,.0f}", cols=(0, 1, 2)):
    return "| " + name + " | " + " | ".join(fmt.format(yr(k, i)) for i in cols) + " |"


a("# ServiceNow（NOW）研究包（2026-11-28；AI 軟體應用 Project；原型 S：席位＋用量混合；「工作流／ITSM」次產業樣板）")
a("")
a("> 金額 US$M；股數百萬股；每股美元（均已依 2025-12-17 的 5 對 1 股票分割重編）；會計年度＝曆年；逐列出處見 `facts_servicenow.csv`（9 欄：指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。標記：Verified／Interested-party／Analogy／Assumed／Derived。")
a("")
a("## (1) 一句話公司描述")
a("ServiceNow 是以 Now Platform 提供企業工作流自動化的軟體公司，主要產品線為 IT 服務管理（ITSM）、IT 營運管理、員工與客戶工作流、資安與風險，並以 Now Assist（Pro Plus 等 AI 加值方案）、assist pack 與代理（agent）用量計價、AI Control Tower 擴張 AI 產品；2025-12 以來已交割 Moveworks、Veza、Armis 三筆併購。10-K FY2025 載明約 8,700 家客戶、訂閱續約率 98%、全職員工 29,187 人（Verified／Interested-party 依事實列）。")
a("")
a("## (2) 官方分部與固定產品線")
a("- 官方分部：**單一應報導分部**（10-K FY2025 附註；主要營運決策者為執行長）。無分部營業利益揭露。")
a("- 官方營收線：Subscription（訂閱）、Professional services and other（專業服務與其他）。地理（Americas／Europe／APAC）為揭露備註，不是分部，不建模。")
a("- 產品線（無分部營收揭露）：技術工作流（ITSM、ITOM）、客戶與員工工作流、創新與資安風險、AI 與資料平台。")
a("")
a("## (3) 分部營收：3 個會計年度＋近 4 季（含對帳列）")
a("| 項目（US$M） | FY2023 | FY2024 | FY2025 |")
a("|---|---|---|---|")
for n, k in (("訂閱營收", "sub"), ("專業服務與其他營收", "ps"), ("營收合計", "rev")):
    a(row(n, k))
a("| 對帳：訂閱＋專業服務 − 營收合計 | " + " | ".join(f"{yr('sub', i) + yr('ps', i) - yr('rev', i):.0f}" for i in range(3)) + " |")
a("")
a("| 項目（US$M） | Q4'25 | Q1'26 | Q2'26 | Q3'26 |")
a("|---|---|---|---|---|")
for lab, k in (("訂閱營收", "sub"), ("專業服務與其他營收", "ps"), ("營收合計", "rev")):
    v = H[k][2]
    a(f"| {lab} | {v[5]:,} | {v[7]:,} | {v[8]:,} | {v[9]:,} |")
a("| 對帳：訂閱＋專業服務 − 營收合計 | " + " | ".join(f"{H['sub'][2][i] + H['ps'][2][i] - H['rev'][2][i]}" for i in (5, 7, 8, 9)) + " |")
a("")
a("FY2021、FY2022 年報營收（5,896、7,245）與訂閱（5,573、6,891）取自研究階段的 10-K 擷取，本版 Hist 頁不含（見未找到清單）。")
a("")
a("## (4) 原型 S（席位＋用量混合）的 KPI")
a("| KPI | 數值 | 期間 | 標記 |")
a("|---|---|---|---|")
for t in [("訂閱續約率", "98%", "FY2025", "Interested-party"), ("客戶數（約）", "8,700", "FY2025 年底（10-K）", "Interested-party"), ("cRPO", "13,650（年增 20.5%）", "2026-09-30", "Interested-party"),
          ("RPO", "29,700", "2026-09-30", "Verified"), ("ACV 逾 500 萬美元客戶數", "680（Q4'25 為 603）", "2026-09-30", "Interested-party"),
          ("AI（Now Assist 等）年淨新增 ACV 目標", "17 億美元（由 10 億調至 15 億再調至 17 億）", "FY2026 目標", "Interested-party"), ("全職員工", "29,187", "FY2025 年底", "Verified")]:
    a("| " + " | ".join(t) + " |")
a("來源誘因：KPI 與目標為公司自訂且定義可變更；AI ACV 為目標而非實績。")
a("")
a("## (5) AI 相關揭露")
for t in [
    "價格：Pro Plus／Now Assist 為訂閱加價方案；assist pack 與代理用量以超出訂閱額度的用量計價。**未找到**單價與每任務價格，本模型以每任務 0.50 美元（區間 0.25–1.00）作量級類比（Analogy，取自 HubSpot Customer Agent 的公開每解決任務價）。",
    "用量與營收（Interested-party）：公司說明 agentic 用量年增逾 13 倍（2026 年初至今）、AI 年淨新增 ACV 目標 17 億美元；AI 產品營收**未找到**，本模型以 FY2026 AI 用量營收 250（區間 100–600，Assumed）起算。",
    "成本（Verified，10-Q）：訂閱毛利率 Q3 74%（去年同期 80%），增加來自併購無形資產攤銷、第三方雲端成本與資料中心折舊；內嵌 AI 推論成本占比未揭露，**分不出來**。",
    "每任務 token：公司未揭露，以 Tokenomics v22.0 工作負載為類比（Analogy）。",
    "席位被取代：續約率 98% 為唯一間接證據；席位數與淨營收留存率**未找到**。",
]:
    a("- " + t)
a("")
a("## (6) 利潤率、人力與股票薪酬（US$M）")
a("| 項目 | FY2023 | FY2024 | FY2025 |")
a("|---|---|---|---|")
for n, k in (("營業利益（GAAP）", "oi"), ("非 GAAP 營業利益（公司口徑）", "ngoi"), ("股票薪酬", "sbc"), ("折舊與攤銷", "da"), ("營業現金流", "cfo"), ("購置不動產與設備", "ppe")):
    a(row(n, k))
a("| 非 GAAP 營業利益率 | " + " | ".join(f"{yr('ngoi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| SBC 占營收 | " + " | ".join(f"{yr('sbc', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| GAAP 營業利益率 | " + " | ".join(f"{yr('oi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("")
a("近四季（Q4'25＋9M26）：營收 15,431、非 GAAP 營業利益 4,811（31.2%）、SBC 2,323（15.1%）。**歷史規模經濟（工作單 G3.1）**：非 GAAP 營業利益率 27.7%→29.6%→31.2% 逐年上升；模型以 FY2023→FY2025 增量利益率（約 38.5%）延伸，不凍結費用率，全期持平為 Sens 下緣。")
a("")
a("## (7) 市場共識（Interested-party；賣方有評等與投行業務關係）")
a("| 項目 | 數值 | 分析師數 | 日期 | 來源 |")
a("|---|---|---|---|---|")
a("| 平均目標價 | 154.88 | 49 | 2026-11-28 查閱 | StockAnalysis |")
a("| FY2026、FY2027 營收與 EPS 共識（Q3 後） | **未找到** | — | — | 取得的預測頁為 2026-02，不採用 |")
a("研究包擷取時（2026-11-28）現價 92.80（2026-11-27 收盤）；2026-10-28 財報後盤後約 −17%。")
a("")
a("## (7a) 市場輸入更新（2026-12-03，工作單 G14）")
a("模型 v0.2 的現價、rf、同業 P/S、相對倍數改讀 `software_ai/data` 的共用資料檔（本研究包上述 2026-11-27／28 的市場數字為前版擷取值，保留作紀錄；賣方目標價與 β 本版未換，只作對照或承重區間）。")
a("")
a("| 項目 | 前版（v0.1） | 本版（v0.2） | 來源檔 |")
a("|---|---|---|---|")
a(f"| 現價 | 92.80（2026-11-27） | {F.HI.PXC['close']:.2f}（{F.HI.PXC['date']}） | data/px/closes_{F.HI.PXD}.csv |")
a(f"| 無風險利率 | 4.85%（FRED DGS10，2026-11-25） | {F.HI.PXR['value']:.2%}（^TNX 收盤，{F.HI.PXR['date']}） | data/market_params_{F.HI.PXD}.json |")
a(f"| 同業中位 P/S（{F.HI.PP_N} 家） | 3.69（2026-11-13 至 11-27 混合；7 家中 3 家逾期） | {F.HI.PP['peer_median_ps']:.2f}（{F.HI.PPD}；逾期 {F.HI.PP['n_stale']} 家） | data/relmult_hist/out/{F.HI.PPF} |")
a(f"| 相對倍數 geo_base | 1.7594 | {F.HI.RM['geo_base']:.4f}（方法 {F.HI.RM_METHOD[:2]}，NOW 數值不變） | data/relmult_hist/out/servicenow.json |")
a("")
a("季度實績：截至 2026-12-02 無新季度實績（最近實績季 Q3 2026，2026-09-30；10-Q 2026-10-28；EDGAR 申報清單於其後只有 Form 4、Form 144；Q4 2026 預計 2027 年 1 月下旬）。")
a("")
a("## (8) 多空各 3 點（含出處）")
a("**多方**")
for t in ["cRPO 13,650 年增 20.5%、RPO 29,700、ACV 逾 500 萬美元客戶 680 家（Q3 2026 新聞稿；Interested-party）。", "非 GAAP 營業利益率 FY2023 27.7%→FY2025 31.2%，指引 FY2026 31.5%、自由現金流率 36%（Q3 新聞稿；Interested-party）。", "AI 年淨新增 ACV 目標由 10 億調高至 17 億美元（Interested-party）；已交割併購擴大平台與資安範圍。"]:
    a("- " + t)
a("**空方**")
for t in ["訂閱毛利率 Q3 74%（去年同期 80%）：併購攤銷、雲端成本與 AI 推論成本上升（10-Q；Verified）。", "席位按人頭計價，AI 代理取代席位的侵蝕在本模型情境 B 下大於按任務計價增量（模型 Thesis 頁；Derived）；續約率 98% 之外無席位留存率證據。", "股價 2026-10-28 財報後約下跌 17%，倍數壓縮；債務由併購增至 7,600 美元百萬，現金由 10,055 降至 6,961（10-Q；Verified）。"]:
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
a("## 附：工作單 G2／G3 落實對照（詳見 README.md）")
a("見 `README.md` 的「工作單 G2／G3 逐條對照」。")
open(os.path.join(F.HERE, "data", "research_servicenow.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")
print("research_servicenow.md", len(L), "行")
