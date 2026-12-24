"""v0.5（2026-12-24）：Val 頁末 0.9「換一種估值方法，評等是什麼」。

只新增列、全部是公式，不改既有儲存格、不進目標價。列出：現行規則、只看 DCF、只看同業（調整前／後）、不做相對倍數調整、
相對倍數係數改用近兩年或目前水準時的目標價與評等。十年係數是現行規則（tools/relative_multiple.py）；其餘只供對照。
"""
from openpyxl.styles import Font, PatternFill

BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")


def _row(ws, prefix, r0=1):
    return next(r for r in range(r0, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip().startswith(prefix))


def apply(wb, name):
    V = wb["Val"]
    med, dcf = f"$B${_row(V, '同業前瞻 P/E 中位數')}", f"$B${_row(V, 'DCF 目標價（情境加權）')}"
    cu, cadj = f"$B${_row(V, 'Comparable 目標價')}", f"$B${_row(V, 'Comparable 目標價（相對倍數調整後）')}"
    tp, fac = f"$B${_row(V, '目標價（DCF 與 Comparable 加權）')}", f"$B${_row(V, '相對倍數調整係數')}"
    cur = f"$B${_row(V, '現價 ÷ 共識未來 12 月 EPS')}"
    h = _row(V, "公司", _row(V, "0.5 相對倍數調整"))            # 十年倍數表表頭；下一列＝本公司，之後 3 列＝同業、2 列＝對照
    own, p1, p2 = h + 1, h + 2, h + 4
    assert V.cell(own, 3).value == "本公司" and V.cell(p2, 3).value == "同業" and [V.cell(p2 + i, 3).value for i in (1, 2, 3)] == ["對照", "對照", None]
    assert str(V.cell(h, 13).value).endswith("2026/10") and str(V.cell(h, 12).value).endswith("2025/10")
    r = V.max_row + 3
    V.cell(r, 1, "0.9 換一種估值方法，評等是什麼（v0.5 新增；只供對照，不進目標價；評等規則同 0.3）").font = BOLD
    for j, x in enumerate(["方法", "目標價（人民幣）", "對現價", "評等", "相對倍數係數", "目標本益比（倍）", "說明"], 1):
        c = V.cell(r + 1, j, x); c.font = BOLD; c.fill = HDR
    r += 2
    two = "+".join(f"{c}{own}/MEDIAN({c}{p1}:{c}{p2})" for c in "LM")
    lo, hi = f"$B${_row(V, '夾值下限')}", f"$B${_row(V, '夾值上限')}"
    mix = lambda k: f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*{cu}*{k}"
    out = {}
    for key, lab, f, k, note in (
            ("rule", "現行規則：DCF 與同業各半，係數取十年中位數", f"={tp}", f"={fac}", "進目標價的是這一列"),
            ("dcf", "只看現金流折現（DCF）", f"={dcf}", None, "量、份額、毛利率與折現率算出來的價值"),
            ("compadj", "只看同業比較（相對倍數調整後）", f"={cadj}", f"={fac}", "同業中位數 × 十年係數 × 12 個月後前瞻 EPS"),
            ("comp", "只看同業比較（不調整）", f"={cu}", "=1", "同業中位數 × 12 個月後前瞻 EPS"),
            ("noadj", "各半，但不做相對倍數調整", mix("1"), "=1", "等於假設" + name + "和同業中位數一樣貴"),
            ("two", "各半，係數改用近兩年平均", None, f"=MIN(MAX(({two})/2,{lo}),{hi})", "2025、2026 兩個年度窗口的「本公司 ÷ 同業中位數」平均；光模組獲利放大之後，市場給的相對倍數比十年中位數低"),
            ("now", "各半，係數改用目前水準（不設 0.5 下限）", None, f"={cur}/{med}", "目前本公司前瞻本益比 ÷ 同業中位數；等於假設倍數完全不回升")):
        V.cell(r, 1, lab)
        if k: V.cell(r, 5, k).number_format = "0.00"; V.cell(r, 6, f"=E{r}*{med}").number_format = "0.0"
        V.cell(r, 2, f or mix(f"E{r}")).number_format = "#,##0.00"
        V.cell(r, 3, f"=B{r}/px-1").number_format = "0.0%"
        V.cell(r, 4, f'=IF(C{r}>0.5,"強力買進",IF(C{r}>0.25,"買進",IF(C{r}>=-0.25,"中立",IF(C{r}>=-0.5,"放空","強力放空"))))')
        V.cell(r, 7, note); out[key] = r; r += 1
    # 第二輪：同業取捨不同時的結果（各半；倍數中位數與十年係數都用那組同業重算）。同業順序固定：互為同業的那家、天孚、光迅、華工、劍橋
    q1 = _row(V, "同業與前瞻 P/E") + 1
    assert [V.cell(q1 + i, 2).value for i in (3, 4)] == ["000988.SZ", "603083.SS"] == [V.cell(p1 + i, 2).value for i in (3, 4)]
    for key, lab, keep in (("all5", "同業五家都納入", (0, 1, 2, 3, 4)), ("add_cig", "同業加回劍橋（電信寬頻占比高、共識家數少）", (0, 1, 2, 4)),
                           ("add_hg", "同業加回華工（光通訊占比不到一半、幾乎沒有成長）", (0, 1, 2, 3))):
        m_, h_ = (",".join(f"${c}${b + i}" for i in keep) for c, b in (("C", q1), ("O", p1)))
        V.cell(r, 1, "各半，" + lab)
        V.cell(r, 5, f"=MIN(MAX($O${own}/MEDIAN({h_}),{lo}),{hi})").number_format = "0.00"
        V.cell(r, 6, f"=E{r}*MEDIAN({m_})").number_format = "0.0"
        V.cell(r, 2, f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*F{r}*$B${_row(V, '12 個月後的前瞻 EPS（情境加權）')}").number_format = "#,##0.00"
        V.cell(r, 3, f"=B{r}/px-1").number_format = "0.0%"
        V.cell(r, 4, f'=IF(C{r}>0.5,"強力買進",IF(C{r}>0.25,"買進",IF(C{r}>=-0.25,"中立",IF(C{r}>=-0.5,"放空","強力放空"))))')
        V.cell(r, 7, "中位數與十年係數都用這組同業重算"); out[key] = r; r += 1
    k0 = _row(V, "12 個月後的前瞻 EPS（情境加權）")
    for key, lab, thr in (("flip_dn", "買進線：目標本益比高於幾倍才是買進", 1.25), ("flip_up", "強力買進線：目標本益比高於幾倍才是強力買進", 1.5)):
        V.cell(r, 1, lab); V.cell(r, 6, f"=(px*{thr}-tp_w_dcf*{dcf})/(1-tp_w_dcf)/$B${k0}").number_format = "0.0"
        V.cell(r, 7, "目標本益比＝同業中位數 × 係數；其他輸入不變"); out[key] = r; r += 1
    return f"v05_post：Val 0.9 節第 {out['rule']}–{r - 1} 列"
