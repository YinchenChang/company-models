# avgo/v070_post.py — v0.7（2026-12-24）展示文字：README 重點觀察 2、3 原為手打的舊數字，改成公式（只改文字，不改任何計算）
def _find(ws, head, col=1, start=1):
    for r in range(start, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").startswith(head): return r
    raise KeyError(head)


def apply(wb):
    RD, P, S = wb["README"], wb["PL"], wb["Sens"]
    e = []; r = 1
    for _ in range(3):
        r = _find(P, "EPS（non-GAAP）", start=r + 1); e.append(r)
    a, b, c = e
    f = []; r = 1
    for r in range(1, P.max_row + 1):
        if str(P.cell(r, 1).value or "").startswith("自由現金流（淨利＋折舊"): f.append(r)
    fr = f[0]; H = {str(P.cell(fr - 1, x).value): P.cell(fr - 1, x).column_letter for x in range(3, 30)}
    fb = (f"PL!{H['FY2027 B']}{fr}", f"PL!{H['FY2028 B']}{fr}")
    P["A1"].value = str(P["A1"].value).replace("FY2026 錨點（Q1–Q3 實績＋Q4 指引）", "FY2026 錨點（全年實績）")
    r2 = _find(RD, '="重點觀察 2'); r3 = _find(RD, "重點觀察 3")
    t = lambda x, m="0.00": f'"&TEXT({x},"{m}")&"'
    v = (f'="重點觀察 2：情境分歧從 FY2028 起：FY2027 EPS 三情境同為 {t(f"PL!E{b}")}；FY2028 A／B／C 為 {t(f"PL!F{a}")}／{t(f"PL!F{b}")}／{t(f"PL!F{c}")}，'
         f'DCF 價格帶 {t("Val!B47", "0")}～{t("Val!C47", "0")}（v0.5 標準版 DCF）。')
    if fb: v += f'PL 頁末自由現金流（non-GAAP 淨利＋折舊 − 資本支出）B 情境 FY2027 約 {t(fb[0], "0.0")}、FY2028 約 {t(fb[1], "0.0")} 十億美元，與淨利幾乎相同（資本支出約為營收 1%）。'
    RD.cell(r2, 1).value = v + '"'
    s = lambda n: t(f"Sens!G{_find(S, n)}", "+0.0%;−0.0%")
    RD.cell(r3, 1).value = (f'="重點觀察 3：FY2027 EPS 最敏感的是 XPU 核心售價（−20% 時 {s("核心售價 ×0.8")}），其次是 TPU 份額（−15pt 時 {s("TPU 份額 −15pt")}，聯發科版 TPU 放量）'
                            f'與 AI 網通（×0.8 時 {s("AI 網通 ×0.8")}）（Sens 頁）。下一個檢驗點是 Q1 FY2027 財報（依往年節奏約 2027 年 3 月上旬）的 AI 半導體營收與下一季指引。"')
    return f"v070_post：README 第 {r2}、{r3} 列改為公式（PL {a}/{b}/{c}；FCF {fb}）"
