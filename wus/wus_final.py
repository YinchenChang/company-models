# 滬電股份 v0.1.0（2026-12-18）最後一步：README 版本沿革改為滬電的實際紀錄。
# 本模型沿用勝宏模型（victory_giant/）的建置與後處理鏈（r3_post、px1105_post、v13_post、px1113_post、px1120_post）；
# 鏈中寫入的 v0.0.x 字樣與日期是建置中間步驟，不是滬電的版本，存檔前在此清掉，只留一列初版說明。數值格不動。
import re

VER, BUILT = "v0.1.0", "2026-12-18"
A1 = (f"滬電股份（002463.SZ）收支與估值模型 {VER}（{BUILT} 初版；AI 半導體 Project：載板與 PCB 次產業；AI 交換器與伺服器高多層 PCB）。"
      "架構沿用勝宏科技模型 victory_giant/ v0.4.7（DCF 標準版 FCFF＋WACC、個股 HTML 版面規格 v1.3、三層協調兩讀數與 C0（實績）、相對倍數調整、每週換價）")
LINE = (f"{VER}（{BUILT}）：初版。Andy 經 Work 回執（2026-12-18）要求在 1 月下單前建模。公司數字取自 2025 年報、2026 半年報與第三季度報告（經券商、媒體與 stockanalysis）；"
        "每 GW AI 高速 PCB 金額、部署 GW 讀 Siliconomics；份額、產能、毛利率、價格指數為本模型假設（In 頁標記）。"
        "現價先依共用換價程序換到 2026-11-20 收盤（每週換價錨點），再由 tools/weekly_px 換到最新收盤。")
REPL = (("（v0.0.4 起；", "（"), ("v0.0.4 起；", ""), ("（v0.4.1）", ""), ("（v0.4.1 標準版 DCF）", "（標準版 DCF）"), ("v0.4 新增，", ""),
        ("DCF（v0.4 標準版）", "DCF（標準版）"), ("與 v0.2 DCF 目標價同一時點", "與 DCF 目標價同一時點"), ("Sens 低／高（Analogy；v0.4.1 起）", "Sens 低／高（Analogy）"))
HIST = re.compile(r'^=?"?v0\.\d')


def apply(wb):
    RD = wb["README"]
    r13 = [r for r in range(1, RD.max_row + 1) if str(RD.cell(r, 1).value or "").strip().startswith("v1.3 展示層")]
    keep = r13[-1] + 9 if r13 else None
    n = 0
    for r in range(2, RD.max_row + 1):
        v = RD.cell(r, 1).value
        if not isinstance(v, str):
            continue
        if r == keep:
            RD.cell(r, 1).value = LINE
        elif v.startswith("版本："):
            RD.cell(r, 1).value = f"版本：{VER}（初版）。架構沿用勝宏科技模型（victory_giant/ v0.4.7），公司數字與假設全部換成滬電；與台光電模型的每 GW CCL 金額口徑分開，Recon 頁對照。"
        elif HIST.match(v) or v.startswith("2026-10-29：加權目標價中的 Comparable"):
            RD.cell(r, 1).value = None; n += 1
    RD["A1"] = A1
    if keep is None:
        RD.cell(RD.max_row + 2, 1, LINE)
    m = 0
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and not v.startswith("=") and not (ws.title == "README" and c.row == 1):
                    w = v
                    for a, b in REPL:
                        w = w.replace(a, b)
                    if w != v:
                        c.value = w; m += 1
    IN = wb["In"]
    k = {IN.cell(x, 1).value: x for x in range(1, IN.max_row + 1) if IN.cell(x, 1).value}
    IN.cell(k["px"], 9).value = ("現價：2026-10-22 收盤 106.96 起，依共用換價程序換到 2026-11-04、11-05、11-13、11-20 收盤（Yahoo Finance 日線；"
                                 "markets/invest_map/data/closes_*.csv），之後由每週換價（tools/weekly_px）換到最新收盤")
    IN.cell(k["fpe"], 9).value = ("stockanalysis 前瞻 P/E 20.66（2026-10-22，當日收盤 106.96）× 現價日收盤 ÷ 106.96（共識前瞻 EPS 視為不變）")
    return f"wus_final：README 版本列清除 {n} 列、A1 與初版說明改寫；繼承版本字樣 {m} 格"
