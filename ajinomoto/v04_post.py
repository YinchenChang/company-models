# 味之素 v0.4（2026-12-25）後處理：Sens「加權目標價相對基準」表末補營運主因（整本重算快照 sens.json）；Val 末 0.8 節「兩種估值方法各是什麼評等」與「兩邊都只用食品 6 家」。
import json, os
from openpyxl.styles import Font, PatternFill

BOLD = Font(bold=True); FOOD = {"2801.T", "2897.T", "2269.T", "2809.T", "MKC", "NESN.SW"}; HDR = PatternFill("solid", fgColor="DDEBF7")


def lab(ws, prefix, start=1):
    return next(r for r in range(start, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(prefix))


def apply(wb):
    SE, V = wb["Sens"], wb["Val"]
    n = 0
    # 1. 營運主因（快照）
    p = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sens.json")
    if os.path.exists(p) and not os.environ.get("COORD_RUN"):
        S = json.load(open(p, encoding="utf-8")); b = S["_base"]["tp"]
        r = lab(SE, "加權目標價相對基準（HTML") + 2
        while SE.cell(r, 1).value: r += 1
        for c in S["cases"]:
            z = S["biz"][c["key"]]
            SE.cell(r, 1, c["label"])
            for col, sd in ((2, "低"), (3, "高")):
                if sd in z: SE.cell(r, col, round(z[sd]["tp"] / b - 1, 6)).number_format = "+0.0%;-0.0%"
            SE.cell(r, 4, "整本重算快照（ajinomoto/sens.json）；" + c["setting"]); r += 1; n += 1
        tp = lab(V, "目標價（DCF 與 Comparable 加權）")
        SE.cell(r + 1, 1, f"快照核對：快照基準目標價 {b:.4f} 與現行目標價的差（應為 0；換價後會有差，相對變動仍可用）"); SE.cell(r + 1, 2, f"=Val!$B${tp}-{b!r}").number_format = "0.0000"
    # 2. 兩種估值方法各自的評等
    REC5 = lambda x: f'IF({x}>=0.5,"強力買進",IF({x}>=0.25,"買進",IF({x}>-0.25,"中立",IF({x}>-0.5,"放空","強力放空"))))'
    r = V.max_row + 3
    V.cell(r, 1, "0.8 兩種估值方法一不一致（v0.4 起；只引用上方，不回饋計算）").font = BOLD; r += 1
    for j, h in enumerate(["讀法", "日圓", "相對現價", "評等"], 1):
        c = V.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    L = lambda t: f"B{lab(V, t)}"
    dcf, cu, ca = L("DCF 目標價（情境加權）"), L("Comparable 目標價（市場主流同業法）"), L("Comparable 目標價（相對倍數調整後）")
    for t, f in (("只看現金流折現", f"={dcf}"), ("只看同業倍數（有做相對倍數調整）", f"={ca}"), ("只看同業倍數（不做相對倍數調整）", f"={cu}"),
                 ("兩法各半，但同業不做相對倍數調整", f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*{cu}")):
        V.cell(r, 1, t); V.cell(r, 2, f).number_format = "#,##0.0"; V.cell(r, 3, f"=B{r}/px-1").number_format = "+0.0%;-0.0%"; V.cell(r, 4, "=" + REC5(f"C{r}")); r += 1
    # 3. 同業兩邊都只用食品 6 家（並列，不進目標價）
    food = [k for k in range(1, V.max_row + 1) if V.cell(k, 3).value == "同業" and V.cell(k, 2).value in FOOD]
    assert len(food) == 6, food
    col = next(c for c in range(4, 25) if str(V.cell(food[0] - 2, c).value).startswith("納入值"))
    from openpyxl.utils import get_column_letter as G
    own = f"B{lab(V, '本公司 10 年中位數（納入值）')}"; med = lab(V, "同業前瞻 P/E 中位數"); eps = L("12 個月後的前瞻 EPS（情境加權）")
    r += 1
    V.cell(r, 1, "同業改成兩邊都只用食品 6 家（並列參考，不進目標價）").font = BOLD; r += 1
    V.cell(r, 1, "味之素對食品 6 家的歷史相對倍數"); V.cell(r, 2, f"={own}/MEDIAN({G(col)}{food[0]}:{G(col)}{food[-1]})").number_format = "0.00"; k = r; r += 1
    V.cell(r, 1, "同業比較目標價（只用食品 6 家）"); V.cell(r, 2, f"=C{med}*B{k}*{eps}").number_format = "#,##0"; V.cell(r, 3, f"=B{r}/px-1").number_format = "+0.0%;-0.0%"; r += 1
    V.cell(r, 1, "加權目標價（同業只用食品 6 家）"); V.cell(r, 2, f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*B{r - 1}").number_format = "#,##0"; V.cell(r, 3, f"=B{r}/px-1").number_format = "+0.0%;-0.0%"
    V.cell(r, 4, "=" + REC5(f"C{r}"))
    return f"v04_post：{n} 處"
