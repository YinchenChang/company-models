# 勝宏 v0.5（2026-12-25）後處理：Sens「加權目標價相對基準」表末補營運主因（整本重算快照 sens.json）；過時文字改正；Val 末「兩種估值方法各是什麼評等」。
import csv, json, os
from openpyxl.styles import Font, PatternFill

BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")


def lab(ws, prefix, start=1):
    return next(r for r in range(start, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(prefix))


def apply(wb):
    SE, V, Q, RD, D = wb["Sens"], wb["Val"], wb["Q"], wb["README"], wb["DCF"]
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
            SE.cell(r, 4, "整本重算快照（victory_giant/sens.json）；" + c["setting"]); r += 1; n += 1
        tp = lab(V, "目標價（DCF 與 Comparable 加權）")
        SE.cell(r + 1, 1, f"快照核對：快照基準目標價 {b:.4f} 與現行目標價的差（應為 0；換價後會有差，相對變動仍可用）"); SE.cell(r + 1, 2, f"=Val!$B${tp}-{b!r}").number_format = "0.0000"
    # 2. 兩種估值方法各自的評等
    REC5 = lambda x: f'IF({x}>=0.5,"強力買進",IF({x}>=0.25,"買進",IF({x}>-0.25,"中立",IF({x}>-0.5,"放空","強力放空"))))'
    r = V.max_row + 3
    V.cell(r, 1, "0.8 兩種估值方法一不一致（v0.5 起；只引用上方，不回饋計算）").font = BOLD; r += 1
    for j, h in enumerate(["讀法", "RMB", "相對現價", "評等"], 1):
        c = V.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    L = lambda t: f"B{lab(V, t)}"
    dcf, cu, ca = L("DCF 目標價（情境加權）"), L("Comparable 目標價（市場主流同業法）"), L("Comparable 目標價（相對倍數調整後）")
    for t, f in (("只看現金流折現", f"={dcf}"), ("只看同業倍數（有做相對倍數調整）", f"={ca}"), ("只看同業倍數（不做相對倍數調整）", f"={cu}"),
                 ("兩法各半，但同業不做相對倍數調整", f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*{cu}")):
        V.cell(r, 1, t); V.cell(r, 2, f).number_format = "#,##0.0"; V.cell(r, 3, f"=B{r}/px-1").number_format = "+0.0%;-0.0%"; V.cell(r, 4, "=" + REC5(f"C{r}")); r += 1
    # 3. 過時文字
    def sub(ws, old, new, must=True):
        k = 0
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and old in c.value and not (ws.title == "README" and c.value.startswith("v0.4")):
                    c.value = c.value.replace(old, new); k += 1
        assert k or not must, (ws.title, old)
        return k
    n += sub(Q, "'+Q3+'", "公司 2026 年第三季度報告（公告編號 2026-082，巨潮 1225644765）")
    n += sub(D, "折舊、資本支出：近三年實績占營收比例，FY2029 起線性收斂到長期穩態", "折舊：近三年實績占營收比例；資本支出：FY2027–29 讀 PL 頁「擴產支出」段（維持性支出＋擴產資本密集度 × 下一年要增加的產能，v0.5 起），FY2030 起線性收斂到長期穩態")
    n += sub(RD, "(4) 未建資本支出與折舊，毛利率的新廠爬坡效果以額外改善近似，DCF 現金流在擴產期偏高估",
             "(4) 資本支出由產能路徑推得（v0.5 起），但沒有逐年折舊表：毛利率假設沒有另外扣新廠折舊，若新廠折舊沒被毛利率涵蓋，獲利偏高估（Sens「新廠折舊多吃掉營收 3 個百分點」）；每 GW 電路板金額 2026 年水準 US$450M 中 161 沒有來源，2028–29 年指數沒有外部來源，且由 NVIDIA 機櫃推得卻套用到全部部署量")
    n += sub(RD, "本模型沒有逐年資本支出排程，折舊、資本支出維持近三年占營收比例", "資本支出 v0.5 起依產能路徑推得，折舊維持近三年占營收比例")
    for ws in (wb["In"], V, D):
        n += sub(ws, "EBIT × 淨利率係數＋營收 ×（折舊比例 − 資本支出比例）− 營運資金增加）× stub_frac", "EBIT × 淨利率係數＋營收 × 折舊比例 − 營運資金增加）× stub_frac − 第四季資本支出 cx_q4（v0.5 起）", must=False)
    n += sub(wb["In"], "本模型 PL 沒有逐年資本支出／折舊列，DCF 維持占營收比例（tools/fcff_dcf.py v2 未給 da／cx）", "折舊維持占營收比例；資本支出 v0.5 起讀 PL 頁「擴產支出」段", must=False)
    # 3b. 同業與本公司共識：第三季財報後（data/inputs/peers.csv；換價錨點 2026-11-20 收盤，見 px_inputs.json）
    P = {q["symbol"]: q for q in csv.DictReader(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "inputs", "peers.csv"), encoding="utf-8"))}
    for r in range(28, 32):
        q = P[V.cell(r, 2).value]
        V.cell(r, 3).value = round(float(q["anchor_px"]) / float(q["ntm_eps"]), 6)
        V.cell(r, 5).value = f"收盤 ÷ 未來 12 個月共識每股盈餘 {float(q['ntm_eps']):.2f} 元（同花順一致預期，{q['asof']}，第三季財報後；{q['source']}）。{q['note']}"; n += 1
    V.cell(32, 1).value = "並列參考（非 A 股，不進目標價；2026-12-23 收盤 ÷ 未來 12 個月共識）：金像電 2368.TW 8.7x（共識 2026-12-07）、TTM Technologies TTMI 8.4x（共識 2026-10-26）；stockanalysis，Interested-party"
    IN = wb["In"]; k = {IN.cell(x, 1).value: x for x in range(1, IN.max_row + 1)}; q = P["300476.SZ"]; rf, rc = k["fpe"], k["cons_feps"]
    IN.cell(rf, 5).value = "=px/cons_feps"; IN.cell(rf, 2).value = "前瞻 P/E（2026-11-20 收盤 ÷ 未來 12 個月共識）"; IN.cell(rf, 7).value = "Derived"; IN.cell(rf, 8).value = q["source"]; IN.cell(rf, 9).value = "v0.5 起由共識每股盈餘算；前版由 2026-10-23 的 14.84 倍依股價換算"
    IN.cell(rc, 5).value = float(q["ntm_eps"]); IN.cell(rc, 2).value = "共識未來 12 個月 EPS（同花順 7 家，2026-12-24）"; IN.cell(rc, 7).value = "Interested-party"; IN.cell(rc, 8).value = q["source"]; IN.cell(rc, 9).value = q["note"]; n += 3
    V.cell(lab(V, "前瞻 P/E（stockanalysis"), 1).value = "前瞻 P/E（現價 ÷ 未來 12 個月共識；同花順 7 家，2026-12-24）"; n += 1

    # 4. In 頁「目標時點」格式
    for k_, fm in (("px_d", "yyyy-mm-dd"), ("tgt_d", "yyyy-mm-dd"), ("ntm_a", "0.0%"), ("ntm_b", "0.0%"), ("ntm_c", "0.0%")):
        c_ = next(wb["In"].cell(x, 5) for x in range(1, wb["In"].max_row + 1) if wb["In"].cell(x, 1).value == k_); c_.number_format = fm
    return f"v05_post：{n} 處"
