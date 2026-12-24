# 設備三檔（klac、amat、tel）共用：Val 頁最後的「同業名單與歷史係數並列」（0.8 節）。
# 每一列都把「同業現在的倍數中位數」和「十年歷史係數」一起重算（只換一邊會算出相反的方向），公式寫在活頁簿，換價後自動更新；不進目標價。
from openpyxl.styles import Font, PatternFill

BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
RATE = 'IF({u}>0.5,"強力買進",IF({u}>0.25,"買進",IF({u}>=-0.25,"中立",IF({u}>=-0.5,"放空","強力放空"))))'
TITLE = "0.8 同業名單與歷史係數並列"


def _row(ws, text, start=1):
    return next(r for r in range(start, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(text))


def _rng(col, rows):
    """連續列合併成範圍：MEDIAN 用。"""
    out = []; rows = sorted(rows)
    for r in rows:
        if out and out[-1][1] == r - 1: out[-1][1] = r
        else: out.append([r, r])
    return ",".join(f"{col}{a}:{col}{b}" if a != b else f"{col}{a}" for a, b in out)


def add(wb, own_eps, own_note, subsets=(), pxfmt="0.00"):
    """own_eps：本公司未來 12 個月共識 EPS 的公式（不含 =）；subsets：[(標籤, [代號…])] 只用這幾家。"""
    V = wb["Val"]
    for k in ("px_d", "tgt_d"):
        sh, c = next(iter(wb.defined_names[k].destinations)); wb[sh][c.replace("$", "")].number_format = "yyyy-mm-dd"
    h = _row(V, "0.2 Comparable") + 2; peers = {}
    while V.cell(h, 2).value and not str(V.cell(h, 2).value).startswith("="): peers[str(V.cell(h, 2).value)] = h; h += 1          # 現在的倍數（C 欄）
    b = _row(V, "0.5 相對倍數調整") + 3; hist = {}
    while V.cell(b, 3).value: hist[str(V.cell(b, 2).value)] = b; b += 1           # 十年中位數（P 欄；第一列是本公司）
    own = list(hist.values())[0]
    assert set(peers) == set(list(hist)[1:]), (peers, hist)
    lo, hi = _row(V, "夾值下限"), _row(V, "夾值上限")
    dcf, feps = _row(V, "DCF 目標價（情境加權）"), _row(V, "12 個月後的前瞻 EPS（情境加權）")
    pmed, fac = _row(V, "同業前瞻 P/E 中位數"), _row(V, "相對倍數調整係數")
    r = V.max_row + 3
    V.cell(r, 1, TITLE + "（同業中位數與十年係數一起重算；只供對照，不進目標價）").font = BOLD; r += 1
    for j, t in enumerate(["讀法", "同業中位數（倍）", "歷史係數", "同業比較（調整後）", "加權目標價", "相對現價", "評等", "說明"], 1):
        c = V.cell(r, j, t); c.font = BOLD; c.fill = HDR
    r += 1; first = r

    def put(label, med, k, note):
        nonlocal r
        V.cell(r, 1, label)
        for j, f, fm in ((2, med, "0.00"), (3, k, "0.000"), (4, f"B{r}*C{r}*B{feps}", pxfmt), (5, f"tp_w_dcf*B{dcf}+(1-tp_w_dcf)*D{r}", pxfmt), (6, f"E{r}/px-1", "0.0%"), (7, RATE.format(u=f"F{r}"), "@")):
            V.cell(r, j, "=" + f).number_format = fm
        V.cell(r, 8, note); r += 1
    K = lambda rows: f"MIN(MAX(P{own}/MEDIAN({_rng('P', rows)}),B{lo}),B{hi})"
    put("本頁基準（全部同業）", f"B{pmed}", f"B{fac}", "應等於加權目標價")
    nm = {t: str(V.cell(x, 1).value).split("（")[0] for t, x in peers.items()}
    for t in peers:
        rest = [u for u in peers if u != t]
        put(f"拿掉{nm[t]}", f"MEDIAN({_rng('C', [peers[u] for u in rest])})", K([hist[u] for u in rest]), "")
    for lab, keep in subsets:
        put(lab, f"MEDIAN({_rng('C', [peers[u] for u in keep])})", K([hist[u] for u in keep]), "")
    put("歷史係數改用現在的水準", f"B{pmed}", f"px/({own_eps})/B{pmed}", "本公司自己的未來 12 個月本益比 ÷ 同業中位數；" + own_note)
    put("不做歷史係數調整", f"B{pmed}", "1", "")
    return f"Val {TITLE}：第 {first}–{r - 1} 列"
