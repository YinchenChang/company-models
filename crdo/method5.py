# v0.5（2026-12-25）：Method 頁——兩種估值方法各自的答案，以及「營收不再成長的情境用較低本益比」的結果。
# 只引用其他頁，不回饋計算；基準仍是 Val 頁的加權目標價。低倍數的低、高與基準用 In 頁 pe_ng。
from openpyxl.styles import Font, Alignment

BOLD = Font(bold=True)


def _lab(ws, p):
    return next(r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(p))


def apply(wb, PB, SUMR, FCX):
    V = wb["Val"]; W = wb.create_sheet("Method")
    v = lambda p, c="B": f"Val!${c}${_lab(V, p)}"
    W["A1"] = "Method — 估值方法對照（v0.5 新增；只引用其他頁，不回饋計算）。目標價與評等以 Val 頁為準，本頁回答「換一種讀法，評等會不會變」"
    W["A1"].font = BOLD
    for j, h in enumerate(("讀法", "目標價（美元）", "對現價", "照評等規則", "說明"), 1): W.cell(3, j, h).font = BOLD
    dcf, med, tp = v("DCF 目標價（情境加權）"), v("同業前瞻 P/E 中位數"), v("目標價（DCF 與 Comparable 加權）")
    alt = lambda c: f"tp_w_dcf*{dcf}+(1-tp_w_dcf)*rm_factor*(tp_wA*B$20*B{c}+tp_wB*C$20*C{c}+tp_wC*D$20*D{c})"
    rows = [("模型採用：DCF 與同業比較各半", f"={tp}", "Val 頁加權目標價"),
            ("只看現金流折現", f"={dcf}", "Val 0.1 節"),
            ("只看同業比較", "=tp_comp_adj", "Val 0.5 節；本公司有效年數不足 7 年，相對倍數調整係數＝1，調整與不調整相同"),
            ("不做相對倍數調整", f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*{v('Comparable 目標價（市場主流同業法）')}", "係數已是 1，與模型採用相同"),
            ("營收不再成長的情境改用較低倍數", "=" + alt(22), "方法選擇，不進基準：FY2029 營收年增不高於永續成長率（In 頁 g_tv）的情境用 In 頁 pe_ng，其餘用同業中位數"),
            ("　同上，較低倍數取低值", "=" + alt(23), "In 頁 pe_ng 低值"),
            ("　同上，較低倍數取高值", "=" + alt(24), "In 頁 pe_ng 高值")]
    for i, (a, f, n) in enumerate(rows, 4):
        W.cell(i, 1, a); W.cell(i, 2, f).number_format = "#,##0.00"; W.cell(i, 3, f"=B{i}/px-1").number_format = "+0.0%;-0.0%"
        W.cell(i, 4, f'=IF(C{i}>0.5,"強力買進",IF(C{i}>0.25,"買進",IF(C{i}>=-0.25,"中立",IF(C{i}>=-0.5,"放空","強力放空"))))'); W.cell(i, 5, n)
    W.cell(12, 1, "評等翻轉點（DCF 不變時）").font = BOLD
    for r, t, u in ((13, "同業倍數高於這個值是強力買進", .5), (14, "同業倍數高於這個值是買進", .25), (15, "同業倍數低於這個值是放空", -.25)):
        W.cell(r, 1, t); W.cell(r, 2, f"=(px*(1+{u})-tp_w_dcf*{dcf})/((1-tp_w_dcf)*{v('12 個月後的前瞻 EPS')}*rm_factor)").number_format = "0.0"
    W.cell(17, 1, "情境明細").font = BOLD
    for j, h in enumerate(("項目", "樂觀（A）", "基準（B）", "保守（C）", "說明"), 1): W.cell(18, j, h).font = BOLD
    lab = {19: "FY2029 營收年增", 20: "12 個月後的前瞻 EPS（½ FY2028＋½ FY2029）", 21: "模型採用的倍數", 22: "改用較低倍數：基準", 23: "改用較低倍數：低", 24: "改用較低倍數：高", 25: "AEC 有效份額相對值 FY2028"}
    for r, t in lab.items(): W.cell(r, 1, t)
    for c, s in zip("BCD", "ABC"):
        E = lambda y: f"PL!{FCX[y]}{SUMR[(s, 'eps')]}"
        W[f"{c}19"] = f"=PL!{FCX[2029]}{PB[s]['g']}"; W[f"{c}19"].number_format = "0.0%"
        W[f"{c}20"] = f"=6/12*{E(2028)}+6/12*{E(2029)}"; W[f"{c}20"].number_format = "0.00"
        W[f"{c}21"] = f"={med}"; W[f"{c}21"].number_format = "0.0"
        for r, n in ((22, "pe_ng"), (23, "pe_ng_lo"), (24, "pe_ng_hi")):
            W[f"{c}{r}"] = f"=IF({c}$19>g_tv,{med},MIN({n},{med}))"; W[f"{c}{r}"].number_format = "0.0"
        W[f"{c}25"] = f"=PL!{FCX[2028]}{PB[s]['rela']}"; W[f"{c}25"].number_format = "0.000"
    W["E25"] = "C 已乘（1 − 最大客戶占比 × 流失比例）"
    W.column_dimensions["A"].width = 46; W.column_dimensions["E"].width = 80
    for c in "BCD": W.column_dimensions[c].width = 16
