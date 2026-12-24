# 味之素 v0.4（2026-12-25）後處理：Sens「加權目標價相對基準」表末補營運主因（整本重算快照 sens.json）；Val 末 0.8 節「兩種估值方法各是什麼評等」與「兩邊都只用食品 6 家」。
import csv, json, os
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
    # 3b. 同業共識（data/inputs/peers.csv）：公式＝錨點日收盤 ÷ 未來 12 個月每股盈餘，每週換價只換分子
    P = {q["symbol"]: q for q in csv.DictReader(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "inputs", "peers.csv"), encoding="utf-8"))}
    at = {}
    for k in range(1, V.max_row + 1):
        q = P.get(V.cell(k, 2).value)
        if q and isinstance(V.cell(k, 3).value, str) and V.cell(k, 3).value.startswith("="):
            V.cell(k, 3).value = f"={float(q['anchor_px']):g}/{float(q['ntm_eps'])!r}" if float(q["anchor_px"]) >= 100 else f"={q['anchor_px']}/{float(q['ntm_eps'])!r}"
            V.cell(k, 5).value = f"收盤 ÷ 未來 12 個月共識每股盈餘 {float(q['ntm_eps']):,.2f}（{q['asof']}，{'財報後' if q['after_results'] == 'Y' else '財報前舊值'}；{q['source']}）。{q['note']}"
            at[q["symbol"]] = k; n += 1
    assert set(at) == set(P), set(P) - set(at)
    # 3c. 決定中位數的那一家是財報前舊值：高低敏感度（並列，不進目標價）
    r += 3
    V.cell(r, 1, "同業中位數的高低敏感度（並列參考，不進目標價；11 家裡 6 家的預估獲利是財報前舊值）").font = BOLD; r += 1
    for j, h in enumerate(["同業（倍數）", "現行", "舊值的 6 家預估獲利少 10%（倍數變高）", "舊值的 6 家預估獲利多 10%（倍數變低）", "是否財報後"], 1):
        c = V.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1; r0 = r
    for sym, q in P.items():
        old = q["after_results"] != "Y"
        V.cell(r, 1, q["name"]); V.cell(r, 2, f"=C{at[sym]}"); V.cell(r, 3, f"=B{r}/0.9" if old else f"=B{r}"); V.cell(r, 4, f"=B{r}/1.1" if old else f"=B{r}"); V.cell(r, 5, "財報前舊值" if old else "財報後")
        for c in (2, 3, 4): V.cell(r, c).number_format = "0.0"
        r += 1
    R_ = lambda c: f"{c}{r0}:{c}{r0 + len(P) - 1}"
    tpf = lambda m: f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*{m}*rm_factor*{eps}"
    V.cell(r, 1, "檢查：上列中位數與 0.2 節中位數的差（應為 0）"); V.cell(r, 2, f"=MEDIAN({R_('B')})-B{med}").number_format = "0.0000"; r += 1
    for t, m in (("中位數往下移一家", f"MEDIAN({R_('B')},0,0)"), ("中位數往上移一家", f"MEDIAN({R_('B')},999,999)"), ("舊值的 6 家預估獲利少 10%", f"MEDIAN({R_('C')})"), ("舊值的 6 家預估獲利多 10%", f"MEDIAN({R_('D')})")):
        V.cell(r, 1, "加權目標價：" + t); V.cell(r, 2, tpf(m)).number_format = "#,##0"; V.cell(r, 3, f"=B{r}/px-1").number_format = "+0.0%;-0.0%"; V.cell(r, 4, "=" + REC5(f"C{r}")); V.cell(r, 5, "=" + m).number_format = "0.0"; r += 1
    V.cell(r, 1, "變成放空的同業中位數（其餘不動）"); V.cell(r, 2, f"=(px*0.75-tp_w_dcf*{dcf})/((1-tp_w_dcf)*rm_factor*{eps})").number_format = "0.0"

    # 4. In 頁「目標時點」格式
    for k_, fm in (("px_d", "yyyy-mm-dd"), ("tgt_d", "yyyy-mm-dd"), ("ntm_a", "0.0%"), ("ntm_b", "0.0%"), ("ntm_c", "0.0%")):
        c_ = next(wb["In"].cell(x, 5) for x in range(1, wb["In"].max_row + 1) if wb["In"].cell(x, 1).value == k_); c_.number_format = fm
    return f"v04_post：{n} 處"
