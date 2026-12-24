"""第二輪修正（2026-12-25）：同業與本公司的前瞻本益比改用 data/inputs/peers_ntm.csv（未來 12 個月每股盈餘），並在 Val 頁末加「0.8 其他合理讀法」。
在每週換價掛鉤之前執行：寫入的是錨點日（2026-11-20）收盤 ÷ 每股盈餘，與 px_inputs.json 的錨點同值；掛鉤再換成最新收盤。
景碩、南電兩個資料夾各放一份相同的檔。"""
import csv
import os

import openpyxl
from openpyxl.styles import Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
HDR = PatternFill("solid", fgColor="DDEBF7")
RATE = 'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'


def _row(ws, prefix):
    return next(r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip().startswith(prefix))


def apply(wb, folder, own, un_file, un_rel):
    V, IN = wb["Val"], wb["In"]
    E = {r["symbol"]: r for r in csv.DictReader(open(os.path.join(HERE, "data", "inputs", "peers_ntm.csv"), encoding="utf-8"))}
    A = {r["symbol"]: float(r["close"]) for r in csv.DictReader(open(os.path.join(ROOT, "markets", "prices", "anchor_20261120.csv"), encoding="utf-8"))}
    pe = lambda t: round(A[t] / float(E[t]["ntm_eps"]), 10)
    src = lambda t: f"收盤 ÷ 未來 12 個月每股盈餘 {float(E[t]['ntm_eps']):,.2f} {E[t]['currency']}（{E[t]['basis']}；{E[t]['source_url']}）。{E[t]['note']}"
    # ---- 同業表 ----
    r0 = _row(V, "同業與前瞻 P/E") + 1
    peers = {}
    for r in range(r0, r0 + 5):
        t = V.cell(r, 2).value
        V.cell(r, 3).value = pe(t); V.cell(r, 5).value = src(t); peers[t] = r
    pm = _row(V, "同業前瞻 P/E 中位數")
    V.cell(pm, 5).value = "ABF 載板同業五家（無中國 A 股）；三星電機、AT&S、Ibiden 是財報前的舊值，但中位數由第三季財報後更新的一家決定"
    # ---- 本公司共識 ----
    ir = {str(IN.cell(r, 1).value): r for r in range(4, IN.max_row + 1) if IN.cell(r, 1).value}
    IN.cell(ir["fpe"], 5).value = pe(own)
    IN.cell(ir["fpe"], 8).value = src(own); IN.cell(ir["fpe"], 9).value = "口徑：收盤 ÷ 未來 12 個月共識每股盈餘"
    IN.cell(ir["cons_feps"], 8).value = src(own); IN.cell(ir["cons_feps"], 9).value = "＝現價 ÷ 前瞻 P/E，等於共識每股盈餘，不隨股價變"
    # ---- 欣興模型自己的 2027 年每股盈餘（基準情境） ----
    P = openpyxl.load_workbook(un_file, data_only=True)["PL"]
    b = _row(P, "情境 B"); un = next(r for r in range(b, b + 14) if P.cell(r, 1).value == "EPS")
    assert "FY2027" in str(P.cell(next(r for r in range(1, b) if P.cell(r, 3).value == "FY2025A"), 5).value)
    un_eps = round(P.cell(un, 5).value, 6)
    # ---- 0.8 其他合理讀法 ----
    d, f, f0 = _row(V, "DCF 目標價（情境加權）"), _row(V, "12 個月後的前瞻 EPS（情境加權）"), _row(V, "相對倍數調整係數")
    q = _row(V, "0.5 相對倍數調整") + 3    # 本公司列；其下五列為同業
    r = V.max_row + 3
    V.cell(r, 1, "0.8 其他合理讀法（各改一項，其餘不變；只並列，不進目標價）").font = Font(bold=True); r += 1
    for j, h in enumerate(("讀法", "目標價", "相對現價", "評等", "同業倍數", "歷史倍數係數", "說明"), 1):
        c = V.cell(r, j, h); c.font = Font(bold=True); c.fill = HDR
    t0 = r + 1; h0 = t0 + 7        # 逐年比值放在讀法表下方
    c0 = lambda t: f"$C${peers[t]}"
    others = ",".join(c0(t) for t in peers if t != "009150.KS")
    allp = lambda sw: ",".join(sw.get(t, c0(t)) for t in peers)
    own_un = f"$C${peers['3037.TW']}*{E['3037.TW']['ntm_eps']}/{un_eps}"
    R = [("讀法：欣興改用本庫自己的 2027 年每股盈餘", f"=MEDIAN({allp({'3037.TW': own_un})})", f"=$B${f0}", f"本庫欣興模型基準情境 {un_eps:.2f} 元（{un_rel}｜PL），低於市場共識 {float(E['3037.TW']['ntm_eps']):.2f} 元，倍數因此較高"),
         ("讀法：同業不含三星電機", f"=MEDIAN({others})", f"=$B${f0}", "三星電機以被動元件為主，載板只占一部分"),
         ("讀法：歷史係數用逐年比值中位數", f"=$B${pm}", f"=MEDIAN($D${h0}:$M${h0})", "每年先算本公司 ÷ 同業中位數，再取中位數（下方一列）"),
         ("讀法：不做歷史倍數調整", f"=$B${pm}", "=1", "係數＝1")]
    for i, (lab, m, k, note) in enumerate(R):
        x = t0 + i
        V.cell(x, 1, lab); V.cell(x, 5, m).number_format = "0.0"; V.cell(x, 6, k).number_format = "0.00"
        V.cell(x, 2, f"=tp_w_dcf*$B${d}+(1-tp_w_dcf)*E{x}*F{x}*$B${f}").number_format = "0.00"
        V.cell(x, 3, f"=B{x}/px-1").number_format = "0.0%"; V.cell(x, 4, "=" + RATE.format(u=f"C{x}")); V.cell(x, 7, note)
    V.cell(h0, 1, "逐年比值（本公司 ÷ 當年同業中位數）")
    for col in "DEFGHIJKLM":
        V[f"{col}{h0}"] = f'=IFERROR({col}{q}/MEDIAN({col}{q + 1}:{col}{q + 5}),"")'; V[f"{col}{h0}"].number_format = "0.00"
