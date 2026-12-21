#!/usr/bin/env python3
"""由 facts_autodesk.py 與 autodesk_inputs.py 產生 data/research_autodesk.md（研究包；數字不手改，改 autodesk_inputs.py 或 facts_autodesk.py 後重跑）。"""
import os

import facts_autodesk as F
import autodesk_inputs as HI

H = {r[0]: r for r in HI.HIST}
L = []
a = L.append


def yr(k, i):
    return H[k][2][i]


def row(name, k, fmt="{:,.0f}", cols=(0, 1, 2)):
    return "| " + name + " | " + " | ".join(fmt.format(yr(k, i)) for i in cols) + " |"


ltm = lambda k: yr(k, 5) + yr(k, 4)
a("# Autodesk（ADSK）研究包（2026-12-21；AI 軟體應用 Project；「設計、文件與協作生產力」次產業；AI 方向：分歧）")
a("")
a("> 金額 US$M；股數百萬股；每股美元；會計年度截止 1 月 31 日（FY2027＝2026-02-01 至 2027-01-31）；逐列出處見 `facts_autodesk.csv`（9 欄）。主來源為 SEC EDGAR 原文（10-K FY2026、10-Q Q3 FY2027、8-K 附件 99.1 新聞稿）與 SEC XBRL companyfacts，以通用 User-Agent 下載；法說會說法、StockAnalysis 與 Yahoo 頁面只作承重區間或對照。")
a("")
a("## (1) 一句話公司描述")
a("Autodesk 賣建築、工程、營建（AEC）、製造（MFG）與媒體娛樂的設計與製作軟體；AutoCAD／LT 是按席位的 2D／3D 製圖工具，Revit、ACC、Forma、Fusion 是承載 BIM 與 CAD／CAM 工程資料的平台；FY2026 營收 7,206，經常性營收 97%。")
a("")
a("## (2) 官方分部與固定產品線")
a("- 官方分部：**單一營運與應報導分部**（10-K FY2026）。")
a("- 產品家族揭露（不是分部；Q3 FY2027 起新口徑）：AEC、AutoCAD 與 AutoCAD LT、MFG、其他產品（M&E＋營運維護，含 2026-08 併入的 MaintainX）。舊口徑有 AECO、AutoCAD、MFG、M&E、其他五列；本模型用新口徑，FY2024–FY2026 以 9M FY2026 重分類比例換算（Derived）。")
a("")
a("## (3) 營收：3 個會計年度＋近 4 季（新口徑；含對帳列）")
a("| 項目（US$M） | FY2024 | FY2025 | FY2026 |")
a("|---|---|---|---|")
for n, k in (("AEC", "aec"), ("AutoCAD 與 AutoCAD LT", "acad"), ("MFG", "mfg"), ("其他產品（M&E＋營運維護）", "ps"), ("營收合計", "rev")):
    a(row(n, k, "{:,.1f}"))
a("| 對帳：四家族合計 − 營收合計 | " + " | ".join(f"{yr('aec', i) + yr('acad', i) + yr('mfg', i) + yr('ps', i) - yr('rev', i):.3f}" for i in range(3)) + " |")
a("")
a("| 項目（US$M） | Q4 FY2026 | Q1 FY2027 | Q2 FY2027 | Q3 FY2027 |")
a("|---|---|---|---|---|")
for lab, k in (("AEC", "aec"), ("AutoCAD 與 AutoCAD LT", "acad"), ("MFG", "mfg"), ("其他產品", "ps"), ("營收合計", "rev")):
    v = H[k][2]
    a(f"| {lab} | {v[5]:,.1f} | {v[7]:,.1f} | {v[8]:,.1f} | {v[9]:,.1f} |")
a("| 對帳：四家族合計 − 營收合計 | " + " | ".join(f"{H['aec'][2][i] + H['acad'][2][i] + H['mfg'][2][i] + H['ps'][2][i] - H['rev'][2][i]:.3f}" for i in (5, 7, 8, 9)) + " |")
a("")
a("年增（Derived，對上年同季）：Q3 FY2027 營收 16.6%（固定匯率 14%）；AEC 19%、AutoCAD 與 LT 11%（固定匯率 9%）、MFG 12.6%、其他產品 35%（MaintainX）。Q1 FY2027 營收年增含 NTM 墊高約 3.5 個百分點。")
a("")
a("## (4) 計價、通路與 KPI")
a("| KPI | 數值 | 期間 | 標記 |")
a("|---|---|---|---|")
for t in [("開票（billings）", "Q3 2,070（+12%）；FY2026 7,771；FY2027 指引 8,600–8,650", "FY2026–FY2027", "Interested-party"),
          ("RPO／cRPO", "7,592／5,302（RPO +3%、cRPO +10%）", "2026-10-31", "Verified"),
          ("NR3", "100–110% 區間上緣", "Q3 FY2027", "Interested-party"),
          ("直接營收占比", "FY2025 42% → FY2026 63%（NTM 後）；TD Synnex 39%→33%→14%", "FY2024–FY2026", "Verified"),
          ("員工", "14,300", "2026-01-31", "Verified")]:
    a("| " + " | ".join(t) + " |")
a("計價結構：訂閱按席位（具名使用者）計價，部分產品有 Flex 點數；**席位數、單價、AI 計價結構未找到。**")
a("")
a("## (5) 新交易模式（NTM）與年度開票的期間效果（明列）")
a("| 期間 | 營收 | 營業利益 | 現金流 | 出處 |")
a("|---|---|---|---|---|")
for t in [("FY2025", "—", "—", "多年期合約改年度開票：營運資金流出（營運資金 −368，Derived）", "10-K、Hist 頁"),
          ("Q4 FY2026", "約 +107", "大致中性", "開票約 +185", "Q4 FY2026 法說會（Interested-party）"),
          ("FY2027", "全年約 +1.5 個百分點（Q1 +3.5、Q3／Q4 無）", "非 GAAP 營業利益率約 −1 個百分點（金額大致中性）", "大致中性", "Q3 FY2027 法說會（Interested-party）"),
          ("FY2028 上半年", "轉為逆風（幅度未揭露；模型 ntm_28 −0.7%，Assumed）", "大致中性（模型不扣非 GAAP 營業利益）", "大致中性", "Q3 FY2027 法說會"),
          ("機制", "夥伴由轉售改代理，公司以總額認列", "夥伴佣金改列營業費用", "直接開票，收款時點改變", "10-K FY2026")]:
    a("| " + " | ".join(t) + " |")
a("")
a("## (6) AI 相關揭露")
for t in [
    "AI 營收與計價結構**未找到**；管理層說尚未對無頭代理自動化收費（Q3 法說會）。本模型 ai_px 10%（5–15%，Assumed，以 Veeva 公開的 10% 作量級類比）、採用率 ad_A／B／C（40／20／8%）。",
    "使用量：Fusion 限制條件統計 380 萬次（法說會，Interested-party）。",
    "AI 對製圖席位的影響：10-K／10-Q 未量化；可取代席位占比 acad_exp 60%（40–80%）、減少率 repl_A／B／C（1／3／6%）皆 Assumed。",
    "每任務 token：公司未揭露，以 Tokenomics v22.5 工作負載為類比（Analogy）。",
]:
    a("- " + t)
a("")
a("## (7) 利潤率、股票薪酬與現金（US$M）")
a("| 項目 | FY2024 | FY2025 | FY2026 |")
a("|---|---|---|---|")
for n, k in (("營業利益（GAAP）", "oi"), ("非 GAAP 營業利益（公司口徑）", "ngoi"), ("股票薪酬（現金流量表）", "sbc"), ("折舊、攤銷與增值", "da"), ("營業現金流", "cfo"), ("資本支出", "ppe")):
    a(row(n, k, "{:,.1f}"))
a("| 非 GAAP 營業利益率 | " + " | ".join(f"{yr('ngoi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| SBC 占營收 | " + " | ".join(f"{yr('sbc', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("| GAAP 營業利益率 | " + " | ".join(f"{yr('oi', i) / yr('rev', i):.1%}" for i in range(3)) + " |")
a("")
a(f"近四季（Q4 FY2026＋9M FY2027）：營收 {ltm('rev'):,.1f}、非 GAAP 營業利益 {ltm('ngoi'):,.1f}（{ltm('ngoi') / ltm('rev'):.1%}）、SBC {ltm('sbc'):,.1f}（{ltm('sbc') / ltm('rev'):.1%}）。資產負債：現金與有價證券 1,901、策略性投資 392、債務本金 4,500（2026-10-31）；MaintainX 淨現金支出 3,538。")
a("")
a("## (8) 市場共識（Interested-party；賣方有評等與投行業務關係）")
a("| 項目 | 數值 | 分析師數 | 日期 | 來源 |")
a("|---|---|---|---|---|")
a("| 平均目標價 | 307.69 | 36 | 2026-12-05 頁面 | StockAnalysis 統計頁 |")
a("| 目標價平均／中位／低／高 | 309.6／310／215／375 | 36 | 2026-11-18 頁面 | StockAnalysis 預測頁 |")
a("| FY2027／FY2028 營收 | 8.32B（+15.5%）／9.24B（+11.0%） | — | 2026-11-18 頁面 | StockAnalysis 預測頁 |")
a("")
a("## (8a) 市場輸入（2026-12-21 建置時讀共用資料檔）")
a("| 項目 | 數值 | 來源檔 |")
a("|---|---|---|")
a(f"| 現價 | {F.HI.PXC['close']:.2f}（{F.HI.PXC['date']}） | markets/invest_map/data/closes_extra_20261221_b2.csv |")
a(f"| 無風險利率 | {F.HI.PXR['value']:.2%}（{F.HI.PXR['date']}） | 美國財政部 10 年期（In 頁 rf） |")
a(f"| 同業中位 P/S（{F.HI.PP_N} 家） | {F.HI.PP['peer_median_ps']:.2f}（{F.HI.PPD}；逾期 {F.HI.PP['n_stale']} 家） | data/relmult_hist/out/{F.HI.PPF} |")
a(f"| 相對倍數（P/S 讀數 × 前瞻 PSG 讀數，幾何平均） | {F.HI.RM_FWD:.4f}（工具原方法 geo_base {F.HI.RM['geo_base']:.4f}） | data/relmult_hist/out/autodesk.json |")
a("")
a("## (9) 多空各 3 點（含出處）")
a("**多方**")
for t in ["AEC 年增 19%、cRPO 年增 10%（Q3 FY2027，Verified）；BIM 與工程資料平台承載跨團隊協作紀錄，轉換成本高。", "非 GAAP 營業利益率由 FY2024 35.7% 升到近四季 39.4%，FY2029 目標 41%（Interested-party）；自由現金流 FY2026 2,409、FY2027 指引約 2,738。", "直接開票（NTM）讓公司掌握客戶資料與定價，AI 計價可直接觸及使用者（10-K；效果未量化）。"]:
    a("- " + t)
a("**空方**")
for t in ["AutoCAD 與 LT 以 2D 製圖與文件為主，最易被 AI 自動化取代；Q3 固定匯率年增 9%，低於 AEC（量化席位證據未找到）。", "NTM 在 FY2028 上半年轉為營收逆風；FY2027 營收年增含約 1.5 個百分點的一次性墊高（法說會）。", "淨負債約 22 億（債務 4,500 對現金 1,901＋策略性投資 392）；MaintainX 36 億美元併購帶來商譽 31 億與整合風險。"]:
    a("- " + t)
a("")
a("## (10) 未找到清單")
for t in F.NOT_FOUND:
    a("- " + t)
a("")
a("## (10a) 分不出來清單")
for t in F.INDISTINGUISHABLE:
    a("- " + t)
a("")
a("## (10b) 未查項目")
for t, n in F.UNCHECKED:
    a(f"- {t}：{n}")
a("")
a("## (11) 量測事實與自訂假設分列")
a("**量測事實（Verified／Derived）：** 財報三表與調節表（Hist 頁）、新口徑產品家族、流通股 208、RSU 與 PSU 4.477、現金與有價證券 1,901、債務本金 4,500、策略性投資 392、MaintainX 購買價分攤。")
a("**公司說法（Interested-party，只作對照）：** 指引（Q4 營收 2,220–2,235；FY2027 營收 8,360–8,375、非 GAAP 營業利益率 39.2–39.3%、自由現金流 2,725–2,750）、NTM 效果、FY2029 41% 目標、賣方目標價與營收共識。")
a("**自訂假設（Assumed／Analogy，一律帶區間）：** AutoCAD、AEC、MFG、其他產品的年增與收斂；可取代席位占比 acad_exp（40／60／80%）、減少率 repl_A／B／C（1／3／6%）、平台係數 plat_fac（0／0.25／0.5）；NTM 逆風 ntm_28（−1.5／−0.7／0%）；AI 計價 ai_px、ad_*、ai_rev_27；增量利益率 inc_m（近四季／47%／55%）；Tokenomics 類比的每任務 token。")
open(os.path.join(F.HERE, "data", "research_autodesk.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")
print("research_autodesk.md", len(L), "行")
