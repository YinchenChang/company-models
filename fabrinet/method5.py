# Method 頁：兩種估值方法各自的答案，以及換一種讀法評等會不會變。只引用其他頁，不回饋計算；目標價以 Val 頁為準。
# 自研晶片讀法、資本支出不收斂兩列要整本重算，數值取自 fabrinet/sens.json 的 method 節（sens_fabrinet.py 產生；每週換價時一併重跑）。
import json, os
from openpyxl.styles import Font

BOLD = Font(bold=True)


def _lab(ws, p):
    return next(r for r in range(1, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(p))


def apply(wb, PB, SUMR, FCX):
    V = wb["Val"]; W = wb.create_sheet("Method")
    snap = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "sens.json"), encoding="utf-8")).get("method", {})
    v = lambda p, c="B": f"Val!${c}${_lab(V, p)}"
    W["A1"] = "Method — 估值方法對照（v0.4 新增；不回饋計算）。目標價與評等以 Val 頁為準，本頁回答「換一種讀法，評等會不會變」"; W["A1"].font = BOLD
    for j, h in enumerate(("讀法", "目標價（美元）", "對現價", "照評等規則", "說明"), 1): W.cell(3, j, h).font = BOLD
    dcf, cmp0, med, tp = v("DCF 目標價（情境加權）"), v("Comparable 目標價（市場主流同業法）"), v("同業前瞻 P/E 中位數"), v("目標價（DCF 與 Comparable 加權）")
    wt = lambda k: f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*{k}*{cmp0}"
    own = next(r for r in range(1, V.max_row + 1) if V.cell(r, 2).value == "FN" and V.cell(r, 3).value == "本公司")
    peers = [r for r in range(own + 1, own + 8) if V.cell(r, 3).value == "同業"]
    rat = lambda c: f"Val!{c}{own}/MEDIAN(Val!{c}{peers[0]}:{c}{peers[-1]})"
    rows = [("模型採用：DCF 與同業比較各半", f"={tp}", "Val 頁加權目標價"),
            ("只看現金流折現", f"={dcf}", "Val 0.1 節"),
            ("只看同業比較（加歷史倍數調整）", "=tp_comp_adj", "Val 0.5 節；係數＝Fabrinet 十年中位數 ÷ 同業十年中位數"),
            ("只看同業比較（不加調整）", f"={cmp0}", "係數 1"),
            ("不做相對倍數調整，與 DCF 各半", wt("1"), "係數 1"),
            ("係數改用現在的實際溢價", wt("B19"), "方法選擇，不進基準"),
            ("係數改用最近三個年度的平均", wt("B20"), "方法選擇，不進基準"),
            ("同業比較不扣 Pillar Two（前版口徑）", f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*tp_comp_adj/comp_ptax", "只供對照"),
            ("資本支出一直維持近期比例，不收斂", snap.get("cxflat", {}).get("tp"), "整本重算快照（fabrinet/sens.json）：FY2027–FY2032 都用 In 頁 fc_cx"),
            ("自研晶片讀法：HPC 用較高的顆數係數", snap.get("cu", {}).get("tp"), "整本重算快照（fabrinet/sens.json）：HPC（AWS 專案）改用 In 頁 cu_b28、cu_b29（保守 cu_c28、cu_c29）；光模組與 DCI 不變")]
    for i, (a, f, n) in enumerate(rows, 4):
        W.cell(i, 1, a); W.cell(i, 2, f).number_format = "#,##0.00"; W.cell(i, 3, f"=B{i}/px-1").number_format = "+0.0%;-0.0%"
        W.cell(i, 4, f'=IF(C{i}>0.5,"強力買進",IF(C{i}>0.25,"買進",IF(C{i}>=-0.25,"中立",IF(C{i}>=-0.5,"放空","強力放空"))))'); W.cell(i, 5, n)
    W.cell(17, 1, "相對倍數係數").font = BOLD
    cf = [("模型採用（十年中位數比）", "=rm_factor", "夾在 0.5～2 之間"),
          ("現在的實際溢價（市場共識每股盈餘）", f"=px/cons_ntm/{med}", "本公司現價 ÷ 財報後的未來 12 個月共識每股盈餘（In 頁 cons_ntm）÷ 同業現在的中位數"),
          ("最近三個年度的平均", f"=AVERAGE({rat('K')},{rat('L')},{rat('M')})", "2023-11～2026-10 三個窗口，逐年本公司 ÷ 同業中位數"),
          ("係數高於這個值是買進", f"=(px*1.25-tp_w_dcf*{dcf})/((1-tp_w_dcf)*{cmp0})", "DCF 與同業倍數不變"),
          ("係數低於這個值是放空", f"=(px*0.75-tp_w_dcf*{dcf})/((1-tp_w_dcf)*{cmp0})", "DCF 與同業倍數不變"),
          ("現在的實際溢價（共識取高值）", f"=px/cons_ntm_hi/{med}", "In 頁 cons_ntm 高值"),
          ("　換成目標價", wt("B23"), "與 DCF 各半")]
    for i, (a, f, n) in enumerate(cf, 18):
        W.cell(i, 1, a); W.cell(i, 2, f).number_format = "0.00"; W.cell(i, 5, n)
    b = snap.get("_base")
    if b: W.cell(26, 1, "快照狀態"); W.cell(26, 2, f'=IF(ABS({tp}-{b!r})<=1E-6*ABS({tp}),"CURRENT","STALE")')
    c = next(c for (c,) in wb["In"].iter_rows(min_col=1, max_col=1) if c.value == "px_date"); wb["In"].cell(c.row, 5).number_format = "yyyy-mm-dd"
    W.column_dimensions["A"].width = 46; W.column_dimensions["E"].width = 80
    for c in "BCD": W.column_dimensions[c].width = 16
