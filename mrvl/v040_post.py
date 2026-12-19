# v0.4.0（2026-12-18）：滾入 Q3 FY27 實績（8-K 2026-12-01）與 Q4 FY27 指引；公司 FY2028 展望、交換器說法、共識與資產負債表日更新。
# 建置腳本在存檔前接在 px1120_post 之後呼叫 apply(wb)。只加版本說明（README A1、本版要點列、沿革追加列）；數值在 build 腳本輸入處（data/inputs/in.csv）改。
from openpyxl.styles import Alignment

VER, OLD, BUILT = "0.4.0", "0.3.7", "2026-12-18"
SHORT = "滾入 Q3 FY27 實績與 Q4 指引、FY2028 展望與共識更新"
NOTE = "滾入 Q3 FY27 實績（Marvell 8-K 2026-12-01 EX-99.1：營收 3.155、資料中心 2.650、non-GAAP 毛利率 58.4%、營業費用 0.660、EPS 1.11，十億美元）與 Q4 FY27 指引（營收 3.900 ± 5%、毛利率 59–60%、營業費用約 0.760、稀釋股數 922M、EPS 1.47 ± 0.09）；FY2027 錨點改為前三季實績＋Q4 指引中點：營收 12.00 → 12.21、資料中心年增 60% → 64.7%（公司「接近 65%」）、EPS 4.20 → 4.33。Q3 法說（二手轉述）：FY2028 營收超過 22（原 20）、資料中心年增約 100%、EPS 接近 9；交換器 FY2028 scale-out 再倍增以上、scale-up 交換器顯著超過 1 → 交換器年增 g_sw28 80% → 250%（Interested-party，低 100%／高 300%）。共識（stockanalysis 2026-12-10）：FY2027 營收 12.07 → 12.20、EPS 4.22 → 4.34；FY2028 營收 19.71 → 21.98、EPS 7.33 → 8.66；共識目標價 341.44 → 254.33。資產負債表日 2026-08-01 → 2026-10-31（現金 3.922、債務本金 4.9999；stub 期無已發放股利）。以 2026-12-11 收盤 148.86：DCF 39.44 → 45.65、Comparable（相對倍數調整後）94.45 → 106.80、加權目標價 66.94 → 76.23（上檔 −55.0% → −48.8%），評等 強力放空 → 放空。拆解：Q3 實績、Q4 指引與資產負債表日 +2.96（→ 69.90）；交換器說法 +6.33。另一側讀數 59.01 → 66.89（強力放空）。Lumentum 全股票併購（2026-11-01 簽約，公司目標 2027 年底前完成）仍不做 pro forma：股數與 Lumentum 營收、綜效都未納入。模型 FY2028 基準營收 18.07、EPS 6.35，仍低於公司展望 22 與 9：差距主要在光互連（市場層光模組市場推得年增約 17%，公司說 scale-out 光互連再倍增）與毛利率（模型 55.9%，公司 59–60%）。"


def apply(wb):
    RD = wb["README"]
    a1 = RD["A1"].value
    head = a1.split("；", 1)[0]
    assert "v" + OLD in head, head[:120]
    RD["A1"].value = head.replace("v" + OLD, "v" + VER, 1) + a1[len(head):] + f"；v{VER}（{BUILT}）：{SHORT}"
    rows = [r for r in range(1, RD.max_row + 1) if str(RD.cell(r, 1).value or "").startswith(f"v{OLD}（")]
    assert len(rows) == 1, rows
    ver_row = rows[0]
    old = RD.cell(ver_row, 1).value
    r = RD.max_row + 1
    RD.cell(r, 1, old); RD.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")   # 前一版本版要點移到沿革（README 末）
    RD.cell(ver_row, 1).value = f"v{VER}（{BUILT}）：{NOTE}"
    return f"v040_post：README!A{ver_row} 改本版要點，前版移 A{r}"
