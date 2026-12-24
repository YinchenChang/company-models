# 科林研發 v0.4（2026-12-25）後處理：同業前瞻 P/E 改為「收盤 ÷ 未來 12 個月 EPS」，版本文字。
# 錨點仍是 2026-11-20 收盤，每週換價 hook 依 px_inputs.json 換成最新收盤（EPS 不變）；同一家同業在各模型用同一個 EPS（2026-12-24 共用表）。
import os

VER, PREV, DATE = "v0.4", "v0.3.8", "2026-12-25"
_SNAP = "Yahoo Finance 共識 2026-11-17（docs/workorders/20261117_新增五家_Yahoo基本面快照.md）"
# 代號 -> (11-20 收盤, 未來 12 個月 EPS, 幣別, 怎麼換成未來 12 個月與出處)
PEERS = {
    "AMAT": (302.630005, 20.171, "美元", "FY2027（2027-10 止）19.40（stockanalysis 2026-12-11）× 10.26／12 ＋ FY2028 24.71（" + _SNAP + "）× 1.74／12"),
    "KLAC": (126.870003, 6.4013, "美元", "FY2027（2027-06 止）5.76 × 6.21／12 ＋ FY2028 7.09 × 5.79／12（stockanalysis 2026-11-09，第一季財報後，分割後口徑）"),
    "ASML": (1266.22, 60.0446, "美元", "每單位 ADR：（FY2026 41.41 × 0.0219 ＋ FY2027 56.43 × 0.9781）歐元 × 1.0703（" + _SNAP + "，第三季財報後）"),
    "8035.T": (8309.0, 479.474, "日圓", "FY2027/3 375.6 × 0.2685 ＋ FY2028/3 517.6 × 0.7315（" + _SNAP + "，10-30 財報後，分割後口徑）"),
}
KEEP = {}   # 沒有財報後共識：維持原倍數，只滾股價
TXT = []
NOTE = "設備市場改用 v0.2（SEMI 2026 年 12 月預測，2027 年起三情境分開）；12 個月後的前瞻每股盈餘改為 FY2028、FY2029 各半年（前版各 8 個月、4 個月）；保守情境中國系統營收折損 20% 改為 40%（MATCH 法案兩院已通過、尚待總統簽署，視為全面執行），並新增樂觀、基準情境的折損參數（基準 0）；同業前瞻本益比改為收盤 ÷ 未來 12 個月共識每股盈餘；共識每股盈餘改 2026 年 11 月 17 日。Val 頁新增 0.8 節並列各種係數讀法。份額係數（公司 2026 年營收 ÷ 市場）照原方法重算，份額漂移維持 0；相對倍數係數、折現率、情境權重不變"
SHORT = "設備市場 v0.2、同業改用未來 12 個月每股盈餘、保守情境納入出口管制法案"


REC5 = lambda x: f'IF({x}>0.5,"強力買進",IF({x}>0.25,"買進",IF({x}>=-0.25,"中立",IF({x}>=-0.5,"放空","強力放空"))))'


def coef_block(wb):
    """Val 頁末 0.8：同一個 DCF 與同業倍數，換不同的相對倍數係數與單一方法時的目標價與評等（全部公式；只列出，不進加權）。"""
    from openpyxl.styles import Font
    V = wb["Val"]
    lab = lambda p, start=1: next(r for r in range(start, V.max_row + 1) if str(V.cell(r, 1).value or "").strip().startswith(p))
    dcf, cu, med, cf = (f"$B${lab(p)}" for p in ("DCF 目標價（情境加權）", "Comparable 目標價（市場主流同業法）", "同業前瞻 P/E 中位數", "相對倍數調整係數"))
    h = lab("0.5 相對倍數調整"); o = next(r for r in range(h, h + 12) if str(V.cell(r, 3).value or "") == "本公司")
    p0 = o + 1; p1 = p0
    while str(V.cell(p1 + 1, 3).value or "") == "同業": p1 += 1
    yr = [f"{c}{o}/MEDIAN({c}{p0}:{c}{p1})" for c in "KLM"]   # 2023/11 起三個年度窗口
    r = V.max_row + 3
    V.cell(r, 1, "0.8 相對倍數係數與單一方法的並列（v0.4 起；只列出，不進加權）").font = Font(bold=True)
    for i, t in enumerate(("讀法", "係數", "目標價", "相對現價", "評等", "說明")): V.cell(r + 1, 1 + i, t).font = Font(bold=True)
    w = lambda c: f"tp_w_dcf*{dcf}+(1-tp_w_dcf)*{cu}*{c}"
    rows = [("基準：十年中位數", f"={cf}", None, "共用方法；進加權的就是這一列"),
            ("近三年平均", "=AVERAGE(" + ",".join(yr) + ")", None, "2024、2025、2026 三個年度窗口（前一年 11 月到當年 10 月）的平均"),
            ("最近一年", "=" + yr[2], None, "2025 年 11 月到 2026 年 10 月"),
            ("現況：現價倍數 ÷ 同業中位數", "=px/(cons_eps27*6.12/12+cons_eps28*5.88/12)/" + med, None, "現價 ÷ 未來 12 個月共識每股盈餘（FY2027 × 6.12／12＋FY2028 × 5.88／12）÷ 同業中位數"),
            ("不做相對倍數調整", 1, None, "係數 1"),
            ("只看 DCF", None, f"={dcf}", "不看同業比較"),
            ("只看同業比較（乘係數）", f"={cf}", f"={cu}*{cf}", "不看 DCF"),
            ("只看同業比較（不乘係數）", 1, f"={cu}", "不看 DCF")]
    pos = {}
    for i, (a, c, t, n) in enumerate(rows):
        q = r + 2 + i; pos[a] = q
        V.cell(q, 1, a); V.cell(q, 2, c if c is not None else "—"); V.cell(q, 3, t or "=" + w(f"B{q}")); V.cell(q, 4, f"=C{q}/px-1"); V.cell(q, 5, "=" + REC5(f"D{q}")); V.cell(q, 6, n)
        V.cell(q, 2).number_format = "0.00"; V.cell(q, 3).number_format = "#,##0.0"; V.cell(q, 4).number_format = "0.0%"
    RD = wb["README"]
    c = next((RD.cell(q, 1) for q in range(1, RD.max_row + 1) if str(RD.cell(q, 1).value or "").startswith('="投資建議「"')), None)
    if c is None: return   # 敏感度與另一側讀數建置沒有白話列
    n = pos["現況：現價倍數 ÷ 同業中位數"]
    c.value += f'&"係數改用現況（"&TEXT(Val!B{n},"0.00")&"）時 "&TEXT(Val!C{n},"#,##0")&" 美元（"&TEXT(Val!D{n},"+0.0%;-0.0%")&"，評等"&Val!E{n}&"）。"'


def apply(wb):
    V = wb["Val"]
    h = next(r for r in range(1, V.max_row + 1) if str(V.cell(r, 1).value or "").startswith("0.2 Comparable"))
    done = 0
    for r in range(h + 2, h + 14):
        t = V.cell(r, 2).value
        if str(V.cell(r, 1).value or "").strip() == "同業前瞻 P/E 中位數":
            break
        if t in PEERS:
            px, eps, ccy, src = PEERS[t]
            V.cell(r, 3).value = round(px / eps, 4)
            V.cell(r, 5).value = f"倍數＝收盤 ÷ 未來 12 個月 EPS {eps:,} {ccy}（自 2026-12-23 起算）：{src}。v0.4 以前是 10 月下旬的倍數只滾股價"
            done += 1
        elif t in KEEP:
            V.cell(r, 5).value = str(V.cell(r, 5).value or "") + KEEP[t]
    assert done == len(PEERS), done
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and ws.title != "README":
                    for a, b in TXT:
                        if a in v:
                            v = v.replace(a, b)
                    if v != c.value:
                        c.value = v
    coef_block(wb)
    import sys
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
    import ver_note
    return f"v040_post：同業 {done} 家；" + ver_note.apply(wb, prev=PREV, ver=VER, built=DATE, note=NOTE, short=SHORT)
