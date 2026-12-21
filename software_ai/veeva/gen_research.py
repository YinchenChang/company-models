#!/usr/bin/env python3
"""由 facts_veeva.py 與 veeva_inputs.py 產生 data/research_veeva.md（研究包；數字不手改，改 veeva_inputs.py 或 facts_veeva.py 後重跑）。"""
import os

import facts_veeva as F
import veeva_inputs as HI

H = {r[0]: r for r in HI.HIST}
L = []
a = L.append


def yr(k, i):
    return H[k][2][i]


def row(name, k, fmt="{:,.0f}", cols=(0, 1, 2)):
    return "| " + name + " | " + " | ".join(fmt.format(yr(k, i)) for i in cols) + " |"


ltm = lambda k: yr(k, 5) + yr(k, 4)
a("# Veeva Systems（VEEV）研究包（2026-12-21；AI 軟體應用 Project；S 原型：按席位＋AI 加價；垂直軟體與專業資訊次產業）")
a("")
a("> 金額 US$M；股數百萬股；每股美元；會計年度截止 1 月 31 日（FY2027＝2026-02-01 至 2027-01-31）；逐列出處見 `facts_veeva.csv`（9 欄：指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。主來源為 SEC EDGAR 原文（10-K FY2026、10-Q Q3 FY2027、8-K 附件 99.1 新聞稿），以通用 User-Agent 下載；投資人日、賣方目標價與同業 P/S 以 WebFetch 讀取。")
a("")
a("## (1) 一句話公司描述")
a("Veeva 是生技醫藥產業的垂直雲：商業端（CRM、資料雲、Crossix、PromoMats 等，按業務代表等使用者席位計價）與 R&D 與品質端（臨床營運、EDC、安全、品質、法規文件 Vault）；客戶 1,552 家（FY2026 年底），前 10 大客戶占總營收 28%（10-K FY2026）。")
a("")
a("## (2) 官方分部與固定產品線")
a("- 官方分部：**單一營運與應報導分部**（10-K FY2026；主要營運決策者為執行長，以合併基礎檢視）。")
a("- 官方營收線：Subscription services（訂閱服務）、Professional services and other（專業服務與其他）。")
a("- 產品領域揭露（不是分部）：Veeva Commercial Solutions（商業解決方案）、Veeva R&D and Quality Solutions（R&D 與品質解決方案）的訂閱營收；本模型分開推導這兩條。")
a("")
a("## (3) 營收：3 個會計年度＋近 4 季（含對帳列）")
a("| 項目（US$M） | FY2024 | FY2025 | FY2026 |")
a("|---|---|---|---|")
for n, k in (("訂閱：商業解決方案", "subcom"), ("訂閱：R&D 與品質解決方案", "subrd"), ("訂閱營收", "sub"), ("專業服務與其他", "ps"), ("營收合計", "rev")):
    a(row(n, k, "{:,.1f}"))
a("| 對帳：訂閱＋專業服務 − 營收合計 | " + " | ".join(f"{yr('sub', i) + yr('ps', i) - yr('rev', i):.3f}" for i in range(3)) + " |")
a("| 對帳：商業＋R&D − 訂閱 | " + " | ".join(f"{yr('subcom', i) + yr('subrd', i) - yr('sub', i):.3f}" for i in range(3)) + " |")
a("")
a("| 項目（US$M） | Q4 FY2026 | Q1 FY2027 | Q2 FY2027 | Q3 FY2027 |")
a("|---|---|---|---|---|")
for lab, k in (("訂閱：商業解決方案", "subcom"), ("訂閱：R&D 與品質解決方案", "subrd"), ("訂閱營收", "sub"), ("專業服務與其他", "ps"), ("營收合計", "rev")):
    v = H[k][2]
    a(f"| {lab} | {v[5]:,.1f} | {v[7]:,.1f} | {v[8]:,.1f} | {v[9]:,.1f} |")
a("| 對帳：訂閱＋專業服務 − 營收合計 | " + " | ".join(f"{H['sub'][2][i] + H['ps'][2][i] - H['rev'][2][i]:.3f}" for i in (5, 7, 8, 9)) + " |")
a("")
a("年增（Derived，對上年同季）：訂閱 Q1 15.0%、Q2 16.3%、Q3 16.1%；商業解決方案訂閱 Q3 13.9%；R&D 與品質訂閱 Q3 18.0%；專業服務 Q3 25.2%（含 Vault CRM 遷移）。")
a("")
a("## (4) 計價與 KPI")
a("| KPI | 數值 | 期間 | 標記 |")
a("|---|---|---|---|")
for t in [("客戶數（總數／商業／R&D 與品質）", "1,552／767／1,196", "2026-01-31", "Verified"),
          ("前 10 大客戶占總營收", "28%（無單一客戶逾 10%）", "FY2024–FY2026", "Verified"),
          ("Vault CRM 前 20 大藥廠承諾", "14 家（前 20 大的 CRM 決定已全部完成）；逾 200 家上線", "Q3 FY2027", "Interested-party"),
          ("Salesforce 平台協議", "2025-09-01 到期，過渡期至 2030-09-01；Veeva CRM 支援到 2029-12-31", "10-Q Q3 FY2027", "Verified"),
          ("Vault AI 代理定價", "簡單 10% 加價", "Q3 FY2027", "Interested-party"),
          ("員工", "7,928", "2026-01-31", "Verified")]:
    a("| " + " | ".join(t) + " |")
a("計價結構：商業端按使用者（業務代表等）席位、R&D 與品質端按使用者或研究與產品計價（10-K）；**CRM 營收與席位數、淨營收留存率未找到。**")
a("")
a("## (5) AI 相關揭露")
for t in [
    "價格：Vault AI 代理採『simple 10% pricing model』（Q3 新聞稿，Interested-party）；適用範圍與營收**未找到**。本模型 ai_px＝10%（Interested-party），乘採用率情境。",
    "產品：Falcon（代理勞動平台）MLR 已上線，臨床受理、安全與法規代理開發中（Q3 新聞稿）；使用第三方大型語言模型（10-Q）。",
    "成本：非 GAAP 訂閱毛利率 9M 約 86.9%（Derived，公司調節表）；內嵌 AI 推論成本占比未揭露，以 emb_pct 0.5%（0.2–1.5%，Assumed）呈現。",
    "每任務 token：公司未揭露，以 Tokenomics v22.5 工作負載為類比（Analogy）。",
    "AI 對業務代表人數的影響：10-K／10-Q 未量化；產業統計**未找到**，repl_A／B／C（1／3／6%）為 Assumed。",
]:
    a("- " + t)
a("")
a("## (6) 利潤率、人力與股票薪酬（US$M）")
a("| 項目 | FY2024 | FY2025 | FY2026 |")
a("|---|---|---|---|")
for n, k in (("營業利益（GAAP）", "oi"), ("非 GAAP 營業利益（公司口徑）", "ngoi"), ("股票薪酬（現金流量表）", "sbc"), ("折舊與攤銷", "da"), ("營業現金流", "cfo"), ("資本支出", "ppe")):
    a(row(n, k, "{:,.1f}"))
a("| 非 GAAP 營業利益率 | " + " | ".join(f"{yr('ngoi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| SBC 占營收 | " + " | ".join(f"{yr('sbc', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| GAAP 營業利益率 | " + " | ".join(f"{yr('oi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("")
a(f"近四季（Q4 FY2026＋9M FY2027）：營收 {ltm('rev'):,.1f}、非 GAAP 營業利益 {ltm('ngoi'):,.1f}（{ltm('ngoi') / ltm('rev'):.1%}）、SBC {ltm('sbc'):,.1f}（{ltm('sbc') / ltm('rev'):.1%}）。**歷史規模經濟**：非 GAAP 營業利益率 FY2024→FY2026 由 35.6% 升到 44.9%，但近四季 44.8% 已持平；FY2024→FY2026 增量利益率約 71%，不宜直接外推，本模型 inc_m 基準 48%（Assumed；低案＝近四季持平、高案＝FY2024–FY2026 斜率）。無債務，現金與短期投資 7,727（2026-10-31）。")
a("")
a("## (7) 市場共識（Interested-party；賣方有評等與投行業務關係）")
a("| 項目 | 數值 | 分析師數 | 日期 | 來源 |")
a("|---|---|---|---|---|")
a("| 平均目標價 | 325.51（Buy） | 30 | 2026-11-29 頁面（早於 Q3 財報） | StockAnalysis |")
a("| FY2028 營收與 EPS 共識 | **未找到** | — | — | 頁面只列平均目標價 |")
a("")
a("## (7a) 市場輸入（2026-12-21 建置時讀共用資料檔）")
a("| 項目 | 數值 | 來源檔 |")
a("|---|---|---|")
a(f"| 現價 | {F.HI.PXC['close']:.2f}（{F.HI.PXC['date']}） | markets/invest_map/data/closes_extra_20261221_b2.csv |")
a(f"| 無風險利率 | {F.HI.PXR['value']:.2%}（{F.HI.PXR['date']}） | 美國財政部 10 年期（In 頁 rf） |")
a(f"| 同業中位 P/S（{F.HI.PP_N} 家） | {F.HI.PP['peer_median_ps']:.2f}（{F.HI.PPD}；逾期 {F.HI.PP['n_stale']} 家） | data/relmult_hist/out/{F.HI.PPF} |")
a(f"| 相對倍數 geo_base | {F.HI.RM['geo_base']:.4f}（方法 {F.HI.RM_METHOD[:2]}） | data/relmult_hist/out/veeva.json |")
a("")
a("季度實績：最近實績季為 Q3 FY2027（期末 2026-10-31；8-K 新聞稿 2026-12-03）；Q4 FY2027 期末 2027-01-31，晚於今日。")
a("")
a("## (8) 多空各 3 點（含出處）")
a("**多方**")
for t in ["R&D 與品質訂閱 FY2024→FY2026 由 905.8 升到 1,426.6（年複合約 25%），Q3 年增 18.0%；IQVIA 的 CRO 臨床營運標準化於 Veeva（新聞稿與 10-Q）。", "前 20 大藥廠的 CRM 決定已全部完成，14 家承諾 Vault CRM（Q3 新聞稿；Interested-party）；轉換是一次性風險，不是持續流失。", "無債務、現金與短期投資 7,727；近四季營業現金流 1,709（Verified）；非 GAAP 營業利益率約 45%。"]:
    a("- " + t)
a("**空方**")
for t in ["Salesforce 已宣布部分大型 Veeva CRM 客戶承諾轉用其 CRM，另有客戶告知轉移意向；IQVIA 把 CRM 軟體授權給 Salesforce（10-Q 風險因子，Verified）。前 20 大中 6 家未承諾 Vault CRM。", "商業端按業務代表席位計價；生技醫藥若以 AI 減少業務代表，計價基礎縮小（量化證據未找到）。", "現價日 P/S 為同業中位的 2.7 倍，高於模型相對倍數係數約 1.96 倍（近 20 季 P/S 與 PSG 兩讀數的幾何平均，合成值）；單看 P/S，近 20 季相對值中位 1.83、最高 2.77；股票薪酬占營收約 14%，費用化後 GAAP 營業利益率約 30%。"]:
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
a("**量測事實（Verified／Derived，取自原文與算術）：** 財報三表與調節表數字（Hist 頁）、產品領域訂閱營收、流通股 163.717、RSU 3.367、選擇權 12.819（履約價 178.82）、現金與短期投資 7,727、購入無形資產攤銷表、有效稅率、近四季營運資金與自由現金流。")
a("**公司說法（Interested-party，只作對照）：** 指引（Q4 營收 950–953、FY2027 營收 3,714–3,717、非 GAAP 營業利益約 1,662）、Vault CRM 承諾數、10% AI 加價、2030 年 60 億美元年化規模目標、賣方目標價。")
a("**自訂假設（Assumed／Analogy，一律帶區間）：** CRM 席位占商業訂閱比 crm_sh（40／55／70%）、業務代表減少率 repl_A／B／C（1／3／6%）、R&D 席位侵蝕係數 rd_fac（0／0.25／0.5）、Salesforce 流失 sf_A／B／C（8／15／25%）、商業與 R&D 核心年增、AI 代理採用率 ad_A／B／C（50／30／12%）、FY2027 AI 營收 ai_rev_27（5／15／40）、每任務等效售價 price_0、增量利益率 inc_m（近四季持平／48%／FY2024–FY2026 斜率）、稅率（19／21／25%）、Q4 年增、β 區間（±0.3）、非流通權益投資 strat_inv（0／0／54.1；其他長期資產 54.1 全數視為投資為上限）。")
open(os.path.join(F.HERE, "data", "research_veeva.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")
print("research_veeva.md", len(L), "行")
