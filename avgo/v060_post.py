# Broadcom v0.6.0（2026-12-18）後處理：滾入 Q4 FY2026 實績（8-K 2026-12-09）與 FY2026 10-K（2026-12-16）。
# 本檔只做兩件事：(1) Coord 頁 J 節 C0（實績）改用全年實績重判（v0.5.7 寫「Q4 財報公布後以全年實績重判」）；(2) README 版號、本版要點、沿革。
# 數值輸入的改動在 build_avgo.py In 頁（Q4 由指引改實績、資產負債表改 2026-11-01、共識與公司展望）；Recon G 節（Q1 FY27 指引對照）也在 build_avgo.py。
# build_avgo.py 在 px1120_post 之後呼叫 apply(wb, ver_row)；環境變數 COORD_RUN／AVGO_SENS 設定時不執行（同 v057_post）。
import os
from openpyxl.styles import Alignment, Font

VER, OLD_VER, BUILT = "0.6.0", "0.5.9", "2026-12-18"
Q4PR = "https://www.sec.gov/Archives/edgar/data/1730168/000173016826000089/avgo-11012026x8kxex99.htm"
SHORT = "滾入 Q4 FY2026 實績與 FY2026 10-K；FY2027 AI 展望 115 → 125、共識與目標價更新；Q1 FY27 指引列入 Recon 對照；C0（實績）以全年實績重判"
GREEN = Font(color="008000")


def _rejudge_c0(wb):
    """J 節：主讀數改為 FY2026 全年實績 vs 層級 CY2026；第二讀數改為 Q4 × 4；原 Q1–Q3 主讀數改列參考。只改既有列的內容，不增刪列。"""
    C = wb["Coord"]; V = wb._v057; Q = wb["Q"]
    rq = next(r for r in range(1, Q.max_row + 1) if Q.cell(r, 1).value == "AI 半導體營收")
    lab = lambda p: next(r for r in range(V["title"], C.max_row + 1) if str(C.cell(r, 1).value or "").startswith(p))
    r_mo, r_g, r_L = lab("已公布月數"), lab("參考：公司 Q4 FY2026 指引"), lab("層級隱含：AI 半導體營收")
    rq1, rq2, rq3 = lab("AI 半導體營收：FY2026 Q1"), lab("AI 半導體營收：FY2026 Q2"), lab("AI 半導體營收：FY2026 Q3")
    rm, rs, rv, rr = V["rm"], V["rs"], V["rv"], V["rv"] + 1
    assert str(C.cell(rr, 1).value).startswith("參考：FY2026 全年"), C.cell(rr, 1).value
    C.cell(V["title"] + 1, 1).value = (
        "方法：個股側＝Broadcom 8-K 已公布的 AI 半導體營收（公司揭露，Verified）。層級側＝Siliconomics 現行版隱含的同口徑值＝XPU 由下而上（顆數 × 份額 × 核心售價＋代購 HBM，未校準；G 表 FY2026 XPU 列的層級值）"
        "＋市場層 AI 網通 Broadcom 歸屬值（G 表 FY2026 AI 網通列的層級值）。時差：層級值是日曆年 CY2026；Broadcom FY2026＝2025-11-03～2026-11-01（比 CY2026 早約兩個月）。"
        "v0.6.0 起（Q4 FY26 實績已公布，2026-12-09）：主讀數＝FY2026 全年實績 vs 層級 CY2026（12 ÷ 12）；第二讀數＝最近一季（Q4）× 4 vs 層級 CY2026。成長年中主讀數偏低、第二讀數偏高，兩者夾住真值。"
        "判定：兩讀數差距都超過 ±15% 且同號 → 對帳中；只有一個超過 → 時差邊界（參考）；都在內 → 一致。不用模型預測、同源值或賣方估計補位。v0.5.7–v0.5.9 的主讀數（Q1–Q3 累計 vs 層級 × 9 ÷ 12）改列本節最後的參考列。")
    C.cell(r_mo, 1).value = "已公布月數（FY2026 Q1–Q4）"; C.cell(r_mo, 2).value = 12
    C.cell(r_mo, 4).value = "2025-11～2026-10"; C.cell(r_mo, 5).value = "會計年度 FY2026＝2025-11-03～2026-11-01；四季＝12 個月"
    C.cell(r_g, 1).value = "AI 半導體營收：FY2026 Q4（公司 8-K）"
    C.cell(r_g, 4).value = "2026-08-03～2026-11-01（Q4）"
    C.cell(r_g, 5).value = "Q 頁 F7；Q4：" + Q4PR + "（v0.5.9 以前本列為 Q4 指引 21.7，只列參考）"
    C.cell(r_g, 6).value = "Verified"
    C.cell(rm, 1).value = "主讀數：AI 半導體營收，FY2026 全年（Q1–Q4）實績 vs 層級 CY2026 × 已公布月數 ÷ 12"
    C.cell(rm, 2).value = f"=B{rq1}+B{rq2}+B{rq3}+B{r_g}"
    C.cell(rm, 6).value = "US$B；公司實績＝四季 AI 半導體營收加總；層級＝CY2026 全年 × 12 ÷ 12"
    C.cell(rm, 9).value = (f'="會計年度比日曆年早約兩個月：FY2026 含 2025-11、12，缺 2026-11、12；成長年中，全年實績因此偏低（主讀數偏低）。以 2026 月份對齊（Q1 取三分之一，Q4 外加兩個月以 Q4 月均值估）試算："'
                           f'&TEXT(B{rq1}/3+B{rq2}+B{rq3}+B{r_g}*5/3,"0.0")&" 對層級 "&TEXT(B{r_L},"0.0")&"，差 "&TEXT((B{rq1}/3+B{rq2}+B{rq3}+B{r_g}*5/3)/B{r_L}-1,"+0.0%;-0.0%")')
    C.cell(rs, 1).value = "第二讀數：AI 半導體營收，最近一季（FY2026 Q4）× 4 vs 層級 CY2026"
    C.cell(rs, 2).value = f"=B{r_g}*4"
    C.cell(rs, 6).value = "US$B；Q4 單季 × 4（年化）；層級＝CY2026 全年"
    C.cell(rs, 7).value = "公司：Broadcom 8-K（Q 頁 F7）；層級同上"
    C.cell(rs, 9).value = "成長年中，最近一季年化偏高；Q4 為 2026-08～10，位於 CY2026 後段"
    C.cell(rv, 9).value = (f'=IF(E{rv}="對帳中","兩讀數同向偏離（全年實績與最近一季年化都高於層級隱含）：依規則開對帳單（Drive 02-AI供應鏈/對帳/），不改上游值；本模型以 FY2026 實績校準（k_x、k_n），FY2027 起的估值不受層級絕對水準影響，只受其成長形狀影響",'
                           f'IF(E{rv}="時差邊界（參考）","兩讀數一個在 ±15% 內、一個超過：層級值落在兩讀數之間，沒有同向偏離；不開改值對帳單","兩讀數都在 ±15% 內：層級隱含與公司實績相容"))')
    C.cell(rr, 1).value = "參考：FY2026 Q1–Q3 累計實績 vs 層級 CY2026 × 9 ÷ 12（v0.5.7–v0.5.9 的主讀數，不判定）"
    C.cell(rr, 2).value = f"=B{rq1}+B{rq2}+B{rq3}"; C.cell(rr, 2).font = Font()
    C.cell(rr, 3).value = f"=B{r_L}*9/12"
    C.cell(rr, 5).value = "參考（舊主讀數，不判定）"
    C.cell(rr, 6).value = "US$B；三季加總；層級＝CY2026 × 9 ÷ 12"
    C.cell(rr, 7).value = "Q 頁 C7:E7"; C.cell(rr, 8).value = "Verified（公司）／Assumed（層）／Derived（線性時差）"
    C.cell(rr, 9).value = "v0.5.9 判定為「時差邊界（參考）」：主讀數在 ±15% 內、第二讀數超過；Q4 實績公布後改以全年實績重判（見上方判定列）"
    return rm, rs, rv


def apply(wb, ver_row):
    if os.environ.get("COORD_RUN") == "1" or os.environ.get("AVGO_SENS") == "1":
        return "v060_post：略過（alt_run／sens_avgo 建置）"
    rm, rs, rv = _rejudge_c0(wb)
    RD = wb["README"]
    cr = wb._v056["RM"]["coord"]
    cv = str(RD.cell(cr, 1).value)
    assert "FY2026 Q1–Q3 累計 " in cv and "依已公布月數折算 " in cv, cv[:200]
    RD.cell(cr, 1).value = cv.replace("FY2026 Q1–Q3 累計 ", "FY2026 全年（Q1–Q4）實績 ", 1).replace("依已公布月數折算 ", "全年 ", 1)
    a1 = RD["A1"].value
    head = a1.split("；", 1)[0]
    assert "v" + OLD_VER in head, head[:120]
    RD["A1"].value = head.replace("v" + OLD_VER, "v" + VER, 1) + a1[len(head):] + f"；v{VER}（{BUILT}）：{SHORT}"
    old = RD.cell(ver_row, 1).value
    assert str(old).startswith("v" + OLD_VER), str(old)[:60]
    r = RD.max_row + 1
    RD.cell(r, 1, old); RD.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")
    TP = lambda lbl: next(rr for rr in range(1, wb["Val"].max_row + 1) if str(wb["Val"].cell(rr, 1).value or "").startswith(lbl))
    tp, up, rec = TP("目標價（DCF 與 Comparable 加權）"), TP("上檔空間"), TP("投資建議")
    dcf, comp = TP("DCF 目標價（情境加權）"), TP("Comparable 目標價（相對倍數調整後）")
    RD.cell(ver_row, 1).value = (
        f'="v{VER}（{BUILT}）：滾入 Q4 FY2026 實績（8-K 2026-12-09：營收 35.442、AI 半導體 22.3、軟體 8.908、non-GAAP 營業利益 23.551、EPS 3.91）與 FY2026 10-K（2026-12-16）。'
        '(1) FY2026 錨點由「Q1–Q3 實績＋Q4 指引」改為全年實績（營收 106.531、AI 58.2）；XPU 校準係數 k_x、網通 k_n、核心毛利率 m_core 依實績重算，FY2027 起沿用。'
        '(2) DCF 資產負債表日 2026-08-02 → 2026-11-01（現金 28.624、債務本金 58.827、租賃 1.159）；stub 期只剩 FY2027 前兩個月；已宣告股利改 Q4 的每股 0.72；折舊、資本支出、股票薪酬、營運資金比率的第三期改用 FY2026 全年。'
        '(3) 公司 FY2027 AI 營收展望 115 → 125（Q4 法說）；FY2028 展望 230 公司未重申；共識 FY2027 營收 173.97 → 179.15、EPS 19.40 → 19.76、目標價 529.10 → 503.98（stockanalysis 2026-12-10）；非 AI 半導體年增 3% → 0%（Q1 FY27 指引年增持平）；客戶機架殘值擔保 29 → 50（公司預計 FY2027 年底）。'
        f'(4) Recon G 節新增 Q1 FY27 指引對照（營收 38.7、AI 26.0、毛利率約 71%、營業利益率約 66%）；Coord J 節 C0 以全年實績重判：「"&Coord!E{rv}&"」（主讀數 "&TEXT(Coord!D{rm},"+0.0%;-0.0%")&"、第二讀數 "&TEXT(Coord!D{rs},"+0.0%;-0.0%")&"）。'
        f'結果：DCF "&TEXT(Val!B{dcf},"0.00")&"、Comparable（調整後）"&TEXT(Val!B{comp},"0.00")&"、加權目標價 "&TEXT(Val!B{tp},"0.00")&"（上檔 "&TEXT(Val!B{up},"+0.0%;-0.0%")&"，"&Val!B{rec}&"）。現價沿用每週換價收盤；Sens、Coord 快照已重跑。"')
    RD.cell(ver_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
    return f"v060_post：README!A{ver_row} 改本版要點，前版移 A{r}；Coord J 節重判（第 {rv} 列）"
