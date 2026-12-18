# v0.4.0（2026-12-18）：滾入 2Q27 實績（8-K 2026-12-01）與 3Q27 指引、2Q27 法說與財報後共識。
# 數值改動都在 build_crdo.py 的輸入列（In 頁；由 crdo/data/inputs/in.csv 擁有）；本檔只寫版本說明（README A1、本版要點列、沿革）。
from openpyxl.styles import Alignment

VER, OLD, BUILT = "0.4.0", "0.3.8", "2026-12-18"
SHORT = "滾入 2Q27 實績與 3Q27 指引（8-K 2026-12-01）、財報後共識"
NOTE = "滾入 2Q27 實績與 3Q27 指引（8-K 2026-12-01 附件 99.1、10-Q 2026-12-02）。(1) Q 頁 2Q27 由指引改實績：營收 0.530 → 0.540、non-GAAP 毛利率 68.0% → 67.6%、營業費用 0.1025 → 0.1028、其他收益與淨利改用公司數字（淨利 0.271、稀釋股數 199.3 百萬股、EPS 1.36）。(2) 全年營收仍取公司「年增逾 85%」下緣（2Q27 法說重申），隱含 4Q27 約 0.80（3Q27 指引 6.45–6.55 億美元）；2H27 毛利率 68% → 66%（3Q27 指引 65–67%，ZR 光學占比上升）；全年平均股數 0.199 → 0.200。(3) DCF 資產負債表日 2026-08-01 → 2026-10-31：現金及短期投資 0.764 → 0.873、租賃 0.026 → 0.025、股數改 2Q27。(4) 最大終端客戶占比 33% → 51%（10-Q，只影響敏感度「最大客戶流失」）。(5) 共識：FY2027 EPS 6.31 → 6.32、FY2028 營收 3.87 → 3.98、EPS 9.69 → 9.92、賣方平均目標價 279.09 → 201.11（只作對帳）。結果（現價 2026-12-11 收盤 88.39）：DCF 51.97 → 51.56、Comparable 216.40 → 215.32、加權目標價 134.18 → 133.44、上檔 +51.8% → +51.0%，評等強力買進不變；另一側讀數 116.43 → 115.78（買進）。同業倍數、rf、β、情境權重與 FY2028 起的份額、毛利率、稅率假設不變；Sens、Coord 快照已重跑。"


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
