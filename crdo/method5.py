# Method 頁：兩種估值方法各自的答案，以及換一種讀法評等會不會變。只引用其他頁，不回饋計算；基準仍是 Val 頁的加權目標價。
# 自研晶片讀法要整本重算，數值取自 crdo/sens.json 的 method 節（crdo/sens_crdo.py 產生；每週換價時一併重跑）。
import json, os
from openpyxl.styles import Font

BOLD = Font(bold=True)
SNAP = [(12, "cst", "自研晶片讀法：自研部分用較高的顆數係數"), (13, "cstf", "　同上，但總量不變（輝達部分同步下修）")]


def _lab(ws, p):
    return next(r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(p))


def apply(wb, PB, SUMR, FCX):
    V = wb["Val"]; W = wb.create_sheet("Method")
    snap = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "sens.json"), encoding="utf-8")).get("method", {})
    v = lambda p, c="B": f"Val!${c}${_lab(V, p)}"
    W["A1"] = "Method — 估值方法對照（v0.5 新增；不回饋計算）。目標價與評等以 Val 頁為準，本頁回答「換一種讀法，評等會不會變」"
    W["A1"].font = BOLD
    for j, h in enumerate(("讀法", "目標價（美元）", "對現價", "照評等規則", "說明"), 1): W.cell(3, j, h).font = BOLD
    dcf, med, tp, feps = v("DCF 目標價（情境加權）"), v("同業前瞻 P/E 中位數"), v("目標價（DCF 與 Comparable 加權）"), v("12 個月後的前瞻 EPS")
    pe = {V.cell(r, 2).value: f"Val!$C${r}" for r in range(_lab(V, "同業與前瞻 P/E") + 1, _lab(V, "同業前瞻 P/E 中位數")) if V.cell(r, 2).value}
    alt = lambda c: f"tp_w_dcf*{dcf}+(1-tp_w_dcf)*rm_factor*(tp_wA*B$24*B{c}+tp_wB*C$24*C{c}+tp_wC*D$24*D{c})"
    rows = [("模型採用：DCF 與同業比較各半", f"={tp}", "Val 頁加權目標價"),
            ("只看現金流折現", f"={dcf}", "Val 0.1 節"),
            ("只看同業比較", "=tp_comp_adj", "Val 0.5 節；本公司有效年數不足 7 年，相對倍數調整係數＝1，調整與不調整相同"),
            ("不做相對倍數調整", f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*{v('Comparable 目標價（市場主流同業法）')}", "係數已是 1，與模型採用相同"),
            ("營收不再成長的情境改用較低倍數", "=" + alt(26), "方法選擇，不進基準：FY2029 營收年增不高於永續成長率（In 頁 g_tv）的情境用 In 頁 pe_ng，其餘用同業中位數"),
            ("　同上，較低倍數取低值", "=" + alt(27), "In 頁 pe_ng 低值"),
            ("　同上，較低倍數取高值", "=" + alt(28), "In 頁 pe_ng 高值"),
            ("同業剔除 Broadcom（規模與軟體業務不可比）", f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*rm_factor*{feps}*MEDIAN({','.join(x for k, x in pe.items() if k != 'AVGO')})", "剩 Astera Labs、Marvell、MACOM 三家")]
    for i, (a, f, n) in enumerate(rows, 4):
        W.cell(i, 1, a); W.cell(i, 2, f); W.cell(i, 5, n)
    for r, k, a in SNAP:
        W.cell(r, 1, a); W.cell(r, 2, snap.get(k, {}).get("tp"))
        W.cell(r, 5, f'="整本重算快照（crdo/sens.json）：AEC 與光學的 "&TEXT(cst_sh,"0%")&" 用自研晶片係數（基準 2028 "&TEXT(cu_b28,"0.00")&"、2029 "&TEXT(cu_b29,"0.00")&"），其餘用"&"' + ("（全體係數 − 自研部分）÷ 其餘占比" if k == "cstf" else "全體係數") + '"')
    for i in range(4, 14):
        W.cell(i, 2).number_format = "#,##0.00"; W.cell(i, 3, f"=B{i}/px-1").number_format = "+0.0%;-0.0%"
        W.cell(i, 4, f'=IF(C{i}>0.5,"強力買進",IF(C{i}>0.25,"買進",IF(C{i}>=-0.25,"中立",IF(C{i}>=-0.5,"放空","強力放空"))))')
    W.cell(16, 1, "評等翻轉點（DCF 不變時）").font = BOLD
    for r, t, u in ((17, "同業倍數高於這個值是強力買進", .5), (18, "同業倍數高於這個值是買進", .25), (19, "同業倍數低於這個值是放空", -.25)):
        W.cell(r, 1, t); W.cell(r, 2, f"=(px*(1+{u})-tp_w_dcf*{dcf})/((1-tp_w_dcf)*{feps}*rm_factor)").number_format = "0.0"
    W.cell(21, 1, "情境明細").font = BOLD
    for j, h in enumerate(("項目", "樂觀（A）", "基準（B）", "保守（C）", "說明"), 1): W.cell(22, j, h).font = BOLD
    lab = {23: "FY2029 營收年增", 24: "12 個月後的前瞻 EPS（In 頁 w_f28 × FY2028＋其餘 FY2029）", 25: "模型採用的倍數", 26: "改用較低倍數：基準", 27: "改用較低倍數：低", 28: "改用較低倍數：高", 29: "AEC 有效份額相對值 FY2028"}
    for r, t in lab.items(): W.cell(r, 1, t)
    for c, s in zip("BCD", "ABC"):
        E = lambda y: f"PL!{FCX[y]}{SUMR[(s, 'eps')]}"
        W[f"{c}23"] = f"=PL!{FCX[2029]}{PB[s]['g']}"; W[f"{c}23"].number_format = "0.0%"
        W[f"{c}24"] = f"=w_f28*{E(2028)}+(1-w_f28)*{E(2029)}"; W[f"{c}24"].number_format = "0.00"
        W[f"{c}25"] = f"={med}"; W[f"{c}25"].number_format = "0.0"
        for r, n in ((26, "pe_ng"), (27, "pe_ng_lo"), (28, "pe_ng_hi")):
            W[f"{c}{r}"] = f"=IF({c}$23>g_tv,{med},MIN({n},{med}))"; W[f"{c}{r}"].number_format = "0.0"
        W[f"{c}29"] = f"=PL!{FCX[2028]}{PB[s]['rela']}"; W[f"{c}29"].number_format = "0.000"
    W["E29"] = "C 已乘（1 − 最大客戶占比 × 流失比例）"
    W.cell(31, 1, "自研晶片讀法：賣給自研晶片平台的比重換低、高值（整本重算快照）").font = BOLD
    for r, k, t in ((32, "cst_lo", "比重取低值"), (33, "cst_hi", "比重取高值")):
        W.cell(r, 1, t); W.cell(r, 2, snap.get(k, {}).get("tp")).number_format = "#,##0.00"; W.cell(r, 3, f"=B{r}/px-1").number_format = "+0.0%;-0.0%"
        W.cell(r, 5, f'="比重 "&TEXT({k.replace("cst_", "cst_sh_")},"0%")')
    b = snap.get("_base")
    if b: W.cell(34, 1, "快照狀態"); W.cell(34, 2, f'=IF(ABS({tp}-{b!r})<=1E-6*ABS({tp}),"CURRENT","STALE")')
    c = next(c for (c,) in wb["In"].iter_rows(min_col=1, max_col=1) if c.value == "px_date"); wb["In"].cell(c.row, 5).number_format = "yyyy-mm-dd"
    W.column_dimensions["A"].width = 52; W.column_dimensions["E"].width = 90
    for c in "BCD": W.column_dimensions[c].width = 16
