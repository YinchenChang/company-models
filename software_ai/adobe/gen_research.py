#!/usr/bin/env python3
"""由 facts_adobe.py 與 ad_inputs.py 產生 data/research_adobe.md（研究包；數字不手改，改 facts_adobe.py／ad_inputs.py 後重跑）。"""
import os

import ad_inputs as AI
import facts_adobe as F

HR = {k: (lab, vals, tag) for k, lab, vals, tag in AI.HIST}
IX = {c: i for i, c in enumerate(AI.HCOLS)}
L = []
a = L.append


def v(k, c, fmt="{:,.0f}"):
    x = HR[k][1][IX[c]]
    return "未找到" if x is None or isinstance(x, str) else fmt.format(x)


a("# Adobe（ADBE）研究包（2026-11-29；AI 軟體應用 Project；「設計與生產力」次產業樣板；原型 S：按席位計價）")
a("")
a("> 金額 US$M；會計年度＝11 月最後一個週五（FY2026＝2025-11-29 至 2026-11-27）；逐列出處見 `facts_adobe.csv`（9 欄：指標、數值、單位、期間、口徑、出處、擷取日、標記、來源誘因）。標記：Verified＝法定申報；Interested-party＝公司或賣方自述；Analogy＝類比；Assumed＝自行假設；Derived＝推算。外部資料只經 WebSearch／WebFetch 取得。")
a("")
a("## (1) 一句話公司描述")
a("Adobe 是創意、文件與行銷軟體公司，以訂閱制向創意專業人士與行銷人員（Creative Cloud、Firefly、GenStudio、Adobe Experience Cloud）及商務與消費者（Acrobat、Express）銷售，並提供 Firefly 生成式 AI 與 AI 加值方案；2026-04 收購 Semrush。")
a("")
a("## (2) 官方分部與固定產品線")
a("- 官方分部：**FY2026 起單一應報導分部**（10-K FY2025 Item 1；10-Q Note 15）。FY2023–FY2025 舊分部為 Digital Media、Digital Experience、Publishing and Advertising（本模型只作對照）。")
a("- 官方營收線與客群：訂閱營收（創意與行銷專業人士 CMP、商務專業人士與消費者 BP&C、其他訂閱）、產品、服務與其他。")
a("- 產品線（無分部營收揭露）：Creative Cloud、Acrobat、Express、Firefly、Experience Cloud（AEM、Analytics、Real-Time CDP、GenStudio）、Semrush。")
a("")
a("## (3) 分部營收：3 個會計年度＋9M＋5 季（含對帳列）")
a("| 項目（US$M） | FY2023 | FY2024 | FY2025 | 9M25 | 9M26 | Q4'25 | Q1'26 | Q2'26 | Q3'26 | Q4'26 |")
a("|---|---|---|---|---|---|---|---|---|---|---|")
for k, lab in (("cmp", "CMP 訂閱"), ("bpc", "BP&C 訂閱"), ("osub", "其他訂閱"), ("sub", "訂閱合計"), ("prod", "產品"), ("svc", "服務與其他"), ("rev", "營收合計"),
               ("seg_dm", "（舊分部）Digital Media"), ("seg_dx", "（舊分部）Digital Experience"), ("seg_pa", "（舊分部）Publishing and Advertising")):
    a(f"| {lab} | " + " | ".join(v(k, c) for c in "CDEFGHJKLM") + " |")
chk = []
for c in "CDEFGHJKLM":
    s = sum(HR[k][1][IX[c]] for k in ("sub", "prod", "svc"))
    chk.append(f"{s - HR['rev'][1][IX[c]]:.0f}")
a("| 對帳：訂閱＋產品＋服務 − 營收合計 | " + " | ".join(chk) + " |")
chk = []
for c in "CDEFGHJKLM":
    s = sum(HR[k][1][IX[c]] for k in ("cmp", "bpc", "osub"))
    chk.append(f"{s - HR['sub'][1][IX[c]]:.0f}")
a("| 對帳：CMP＋BP&C＋其他訂閱 − 訂閱合計 | " + " | ".join(chk) + " |")
a("| 對帳：舊分部合計 − 營收合計 | " + " | ".join(f"{sum(HR[k][1][IX[c]] for k in ('seg_dm', 'seg_dx', 'seg_pa')) - HR['rev'][1][IX[c]]:.0f}" if c in "CDE" else "—" for c in "CDEFGHJKLM") + " |")
a("")
a("Q4'25 為 FY2025 減 9M25（Derived）；Q1'26 與 10-Q 9M26 減 Q2 減 Q3 一致（Derived 核對）；Q4'26 取自 2026-12-09 新聞稿（兩客群四捨五入到 1,000 萬美元；其他訂閱為差額）。")
a("")
a("## (4) 原型 S（席位計價）的 KPI")
a("| KPI | FY2025 | Q1'26 | Q2'26 | Q3'26 | 標記 |")
a("|---|---|---|---|---|---|")
a("| Total Adobe ARR（US$M） | " + " | ".join(v("arr", c) for c in "EJKL") + " | Interested-party |")
a("| RPO（US$M） | " + " | ".join(v("rpo", c) for c in "EJKL") + " | Verified |")
a("| 現金＋短期投資（US$M） | " + " | ".join(v("cashinv", c) for c in "EJKL") + " | Verified |")
a("| 全職員工 | 31,360 | 未找到 | 未找到 | 未找到 | Verified |")
a("")
a("席位數與每席位年費：**未找到**（Adobe 不揭露）。AI-first ARR：Q2 超過 500、Q3 超過 650（年增超過 150%），公司自訂指標（Interested-party）。")
a("來源誘因：ARR 與 AI-first ARR 為公司自訂指標，定義可變更，傾向呈現成長。")
a("")
a("## (5) AI 相關揭露")
for t in [
    "價格（Verified，公司官網）：Firefly 個人方案 Standard 9.99 美元／月，含 2,000 點，約 400 張圖像或 20 支 5 秒影片（以此推 圖像約 0.025、5 秒影片約 0.50 美元，Derived；90%／10% 加權約 0.0725 美元，Assumed）。",
    "用量與營收（Interested-party，公司說法）：AI-first ARR 超過 650 百萬美元（Q3 FY2026）、Firefly 應用 ARR Q3 季增約 40%、免費增值使用者超過 1 億。AI-first 營收美元值**未找到**。",
    "成本（Verified，10-Q）：訂閱營業成本含「AI inferencing costs」；Q3 訂閱成本年增 24%，託管與資料中心貢獻 22 個百分點；GAAP 毛利率 Q3 88.7%（去年同期 89.3%）；非 GAAP 營業利益率 Q3 44.0%（去年同期 46.3%）。",
    "定價策略（Interested-party）：公司將 Creative Cloud 調價遞延以促進 AI 方案採用。",
    "**未找到**：生成請求量、圖像與影片生成的 token 量、推論成本占營收比、席位被取代的量化證據。推論成本以 Tokenomics v22.0 文字任務工作負載為 Analogy（待 AI供應鏈 登錄生成式媒體推論成本）。",
]:
    a("- " + t)
a("")
a("## (5a) 財報後事件與領導層（2026-11-29 查證）")
a("- 執行長 Shantanu Narayen 卸任、轉任董事會執行主席（Executive Chair）；Anil Chakravarthy 2026-12-01 接任（公司公告，第二來源轉述；Interested-party）。財務長 Dan Durn 2026-06-15 離職，Steve Day 代理。")
a("- FTC／DOJ ROSCA 案 2026-03 和解，金額未揭露（Verified，10-Q 或有事項）。")
a("- 「分不出來」：領導層更換是否改變 FY2027 以後的成本率、定價或產品路線，現有證據分不出來；不入模型，不改預測值。")
a("")
a("## (6) 利潤率與股票薪酬（US$M）")
a("| 項目 | FY2023 | FY2024 | FY2025 | 近四季 |")
a("|---|---|---|---|---|")
for k, lab in (("oi", "營業利益（GAAP）"), ("ngoi", "營業利益（非 GAAP，公司口徑）"), ("sbc", "股票薪酬"), ("cfo", "營業現金流"), ("da", "折舊與攤銷"), ("ppe", "資本支出")):
    a(f"| {lab} | " + " | ".join(v(k, c) for c in "CDEI") + " |")
a("| 非 GAAP 營業利益率 | " + " | ".join(f"{HR['ngoi'][1][IX[c]] / HR['rev'][1][IX[c]]:.1%}" for c in "CDE") + f" | {(HR['ngoi'][1][IX['H']] + HR['ngoi'][1][IX['G']]) / (HR['rev'][1][IX['H']] + HR['rev'][1][IX['G']]):.1%} |")
a("| SBC 占營收 | " + " | ".join(f"{HR['sbc'][1][IX[c]] / HR['rev'][1][IX[c]]:.1%}" for c in "CDE") + f" | {(HR['sbc'][1][IX['H']] + HR['sbc'][1][IX['G']]) / (HR['rev'][1][IX['H']] + HR['rev'][1][IX['G']]):.1%} |")
a("")
a("**歷史規模經濟（工作單 G3.1）**：非 GAAP 增量營業利益率 FY2023→FY2025 約 47%、FY2024→FY2025 約 43%、9M26 對 9M25 約 36%、Q3 對去年同期約 26%——逐年下滑（託管與資料中心成本、Semrush、AI 推論）。模型取 9M26 對 9M25 斜率（Derived，基準 36%），低案 Q3 單季斜率 26%，高案全期持平 45.4%。")
a("")
a("## (7) 市場共識（Interested-party；賣方有評等與投行業務關係）")
a("| 項目 | 數值 | 日期 | 來源 |")
a("|---|---|---|---|")
a("| 平均目標價 | 272.31（39 位；低 195／高 373；中位 260.50；Hold） | 2026-10-13 | StockAnalysis（S&P Global） |")
a("| FY2026 營收共識 | 26,610 | 2026-10-13 | 同上 |")
a("| FY2027 營收共識 | 29,040 | 2026-10-13 | 同上（摘要框） |")
a("| FY2027 非 GAAP EPS 共識 | 27.51 | 2026-10-13 | 同上 |")
a("研究包擷取時（2026-11-27）現價 234.79（Fox Business 與 StockAnalysis 兩處同值；對照 Trading Economics 敘述句 234.14）；模型 v0.2 改讀共用收盤檔，見 (7a)。賣方共識資料日 2026-10-13，距現價日 2026-12-02 逾期。")
a("")
a("## (7a) 市場輸入更新（2026-12-03，工作單 G14）")
a("模型 v0.2 的現價、rf、同業 P/S、相對倍數改讀 `software_ai/data` 的共用資料檔（上述 2026-11-27 的市場數字為前版擷取值，保留作紀錄；賣方共識本版未換，只作對照）。")
a("")
a("| 項目 | 前版（v0.1） | 本版（v0.2） | 來源檔 |")
a("|---|---|---|---|")
a(f"| 現價 | 234.79（2026-11-27） | {AI.PXC['close']:.2f}（{AI.PXC['date']}） | data/px/closes_{AI.PXD}.csv |")
a(f"| 無風險利率 | 4.85%（FRED DGS10，2026-11-25） | {AI.PXR['value']:.2%}（^TNX 收盤，{AI.PXR['date']}） | data/market_params_{AI.PXD}.json |")
a(f"| 同業中位 P/S（7 家） | 4.46（2026-11-27 目標；4 家非當日資料） | {AI.PP['peer_median_ps']:.2f}（{AI.PPD}；逾期 {AI.PP['n_stale']} 家） | data/relmult_hist/out/{AI.PPF} |")
a(f"| 相對倍數 geo_base | {AI.RMJ['geo_base']:.4f} | {AI.RMJ['geo_base']:.4f}（方法 v2，數值不變） | data/relmult_hist/out/adobe.json |")
a("")
a("季度實績（v0.3，2026-12-17）：Q4 FY2026 已於 2026-12-09 公布（8-K 附件 99.1），已滾入模型；10-K 預計 2027-01 申報。")
a("")
a("## (7b) Q4 FY2026 財報與 FY2027 目標（2026-12-09；v0.3 滾入）")
for t in ["Q4 營收 6,866（年增 11%）、FY2026 26,642（年增 12%）；年底 Total Adobe ARR 28.10B，年增 9.5%，低於公司目標 10.2%（Verified／Interested-party）。",
          "新三分類（FY2027 起）：FY2026 Creativity 11,890（+9%）、Productivity 7,490（+15%）、CXO 6,390（+18%）；Q4 Creativity 只增 6%（Interested-party）。",
          "FY2027 目標：營收 27,900–28,100（含第 53 週約 520）；年底 ARR 年增約 3%；Creativity 約持平、Productivity 高單位數、CXO 低雙位數；非 GAAP 營業利益率約 45%；非 GAAP EPS 28.00–28.20（Interested-party）。",
          "AI-first 營收 FY2026 超過 450、FY2027 目標超過 850（法說第二來源轉述）；法說稱 ARR 未達是個人用戶獲取與企業擴約不如目標；FY2027 不假設全面調價（Interested-party）。"]:
    a("- " + t)
a("")
a("## (8) 多空各 3 點（含出處）")
a("**多方**")
for t in ["AI-first ARR 超過 650 百萬美元、年增超過 150%，Firefly 應用 ARR 季增約 40%（Q3 FY2026 法說，Nasdaq 轉述；Interested-party）；免費增值使用者超過 1 億。",
          "Total Adobe ARR 27.5B（年增 11.2%）、RPO 22.16B（Q3 10-Q；Verified）；非 GAAP 營業利益率約 45%、9M26 回購 6.82B（10-Q；Verified）。",
          f"P/S {AI.PP_OWN:.2f}（現價 {AI.PXC['close']:.2f}，{AI.PXC['date']} 計）低於同業中位 {AI.PP['peer_median_ps']:.2f}（市值 ÷ TTM 營收；Derived，software_ai/data/relmult_hist）；賣方平均目標價 272.31 高於現價（StockAnalysis，2026-10-13；Interested-party）。"]:
    a("- " + t)
a("**空方**")
for t in ["Q3 訂閱成本年增 24%、託管與資料中心貢獻 22 個百分點；非 GAAP 營業利益率年減 2.3 個百分點（Q3 10-Q；Verified）——AI 推論與 Semrush 稀釋利潤率。",
          "FY2026 Total ARR 年增目標 10.2%（公司指引；Interested-party）低於近年；公司為促進採用遞延 Creative Cloud 調價（法說；Interested-party）；生成式工具取代創意席位的風險公司不量化（未找到）。",
          "領導層更換（執行長 2026-12-01、代理財務長）與 2026-03 FTC／DOJ 和解（sec-api.io 2026-10-10；10-Q）；2026 年併購（Semrush 1,874、Topaz Labs 約 340 待交割）與商譽減損 70。"]:
    a("- " + t)
a("")
a("## (9) 未找到清單")
for t in F.NOT_FOUND:
    a("- " + t)
a("")
a("## 附：工作單 G2／G3 落實對照（詳見 README.md）")
a("見 `README.md` 的「工作單 G2／G3 逐條對照」。")
open(os.path.join(F.HERE, "data", "research_adobe.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")
print("research_adobe.md", len(L), "行")
