# mrvl/v050_post.py — v0.5（2026-12-24）展示文字：README 重點觀察 2、3 原為手打的舊數字，改成公式（只改文字，不改任何計算）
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
    r2 = _find(RD, '="重點觀察 2'); r3 = _find(RD, "重點觀察 3")
    t = lambda x, m="0.00": f'"&TEXT({x},"{m}")&"'
    RD.cell(r2, 1).value = (f'="重點觀察 2：情境分歧主要從 FY2029 起：FY2028 EPS 只因網通 CPO 情境（A＝替代快 → 可插拔模組少 → 光晶片組少）略有差異，A／B／C 為 {t(f"PL!E{a}")}／{t(f"PL!E{b}")}／{t(f"PL!E{c}")}；'
                            f'FY2029 A／B／C 為 {t(f"PL!F{a}")}／{t(f"PL!F{b}")}／{t(f"PL!F{c}")}，DCF 價格帶 {t("Val!B47", "0")}～{t("Val!C47", "0")}（v0.3 標準版 DCF）。"')
    s = lambda n: t(f"Sens!G{_find(S, n)}", "+0.0%;−0.0%")
    RD.cell(r3, 1).value = (f'="重點觀察 3：FY2028 EPS 最敏感的是光互連：每模組光晶片組金額 ×0.8 時 {s("每模組晶片組 ×0.8")}、光晶片組份額 −10pt 時 {s("光晶片組份額 −10pt")}；XPU 方面 TPU 份額 +5pt 為 {s("TPU 份額 +5pt")}（Sens 頁）。'
                            f'下一個檢驗點是 Q4 FY27 財報（依往年節奏約 2027 年 3 月上旬）的資料中心營收與光互連成長。"')
    return f"v050_post：README 第 {r2}、{r3} 列改為公式（PL {a}/{b}/{c}）"
