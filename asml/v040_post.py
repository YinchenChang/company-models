# ASML v0.4（2026-12-25）後處理：同業前瞻 P/E 改為「收盤 ÷ 未來 12 個月 EPS」，版本文字。
# 錨點仍是 2026-11-20 收盤，每週換價 hook 依 px_inputs.json 換成最新收盤（EPS 不變）；同一家同業在各模型用同一個 EPS（2026-12-24 共用表）。
import os, re

VER, PREV, DATE = "v0.4", "v0.3.8", "2026-12-25"
_SNAP = "Yahoo Finance 共識 2026-11-17（docs/workorders/20261117_新增五家_Yahoo基本面快照.md）"
# 代號 -> (11-20 收盤, 未來 12 個月 EPS, 幣別, 怎麼換成未來 12 個月與出處)
PEERS = {
    "AMAT": (302.630005, 20.171, "美元", "FY2027（2027-10 止）19.40（stockanalysis 2026-12-11）× 10.26／12 ＋ FY2028 24.71（" + _SNAP + "）× 1.74／12"),
    "LRCX": (183.270004, 10.9202, "美元", "FY2027（2027-06 止）9.65 × 6.12／12 ＋ FY2028 12.24 × 5.88／12（" + _SNAP + "，第一季財報後）"),
    "KLAC": (126.870003, 6.4013, "美元", "FY2027（2027-06 止）5.76 × 6.21／12 ＋ FY2028 7.09 × 5.79／12（stockanalysis 2026-11-09，第一季財報後，分割後口徑）"),
    "8035.T": (8309.0, 479.474, "日圓", "FY2027/3 375.6 × 0.2685 ＋ FY2028/3 517.6 × 0.7315（" + _SNAP + "，10-30 財報後，分割後口徑）"),
}
KEEP = {"ASM.AS": "；v0.4：找不到第三季財報後的共識，維持 10 月 23 日的倍數（隱含 EPS 27.16 歐元）只滾股價；若改用 10 月 6 日的共識（財報前，未來 12 個月 31.41 歐元）是 19.6 倍，兩者都不影響中位數"}   # 沒有財報後共識：維持原倍數，只滾股價
TXT = [("CY2026 起 SEMI 2026-07 年中預測，Interested-party）；只用於對帳", "CY2026 起仍是 SEMI 2026-07 年中預測，Interested-party；設備市場模型已改用 SEMI 2026-12 預測，兩者的差距就是兩版預測的差）；只用於對帳")]
NOTE = "設備市場改用 v0.2（SEMI 2026 年 12 月預測，2027 年起三情境分開）；目標時點與前瞻每股盈餘的期間改由股價日自動算（現在是 2027 年約 2%、2028 年約 98%；前版固定 2027 年 2 個月加 2028 年 10 個月）；裝機基礎管理 2027 年成長改由第三季實績與第四季指引推得（樂觀 21%、基準 14%、保守 3%；前版 12%、8%、3%）；中國系統營收：基準每年 −10% 改為持平（公司說 2027 年以後占比類似），保守情境每年 −25% 改為 2027 年起少四成並維持（出口管制法案待簽署，只放保守情境）；同業前瞻本益比改為收盤 ÷ 未來 12 個月共識每股盈餘；共識每股盈餘改 2026 年 11 月 17 日。Val 頁新增 0.8 節並列各種係數讀法、0.9 節並列同業取捨；產能與中國的說明文字改寫。相對倍數係數、折現率、情境權重、微影強度每年 3% 不變"
VER2, DATE2 = "v0.4.1", "2026-12-30"
NOTE2 = "出口管制法案改放進三個情境——美國 S.6088 法案（國會 2026 年 12 月 21 日通過，總統說不簽名但讓它生效，預計 2027 年 1 月 1 日成為法律）讀到條文後，中國營收折損 樂觀與基準 0 → 40%、保守 40% → 60%（都是假設）。前版只放保守情境。其他輸入與方法不變"
SHORT2 = "出口管制法案改放進三個情境"
SHORT = "設備市場 v0.2、同業改用未來 12 個月每股盈餘、裝機基礎管理 2027 年、保守情境納入出口管制法案"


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
            ("現況：現價倍數 ÷ 同業中位數", "=px/(cons_eps26*wn26+cons_eps27*(1-wn26))/" + med, None, "現價 ÷ 未來 12 個月共識每股盈餘（2026、2027 年依股價日加權，In 頁 wn26）÷ 同業中位數"),
            ("不做相對倍數調整", 1, None, "係數 1"),
            ("只看 DCF", None, f"={dcf}", "不看同業比較"),
            ("只看同業比較（乘係數）", f"={cf}", f"={cu}*{cf}", "不看 DCF"),
            ("只看同業比較（不乘係數）", 1, f"={cu}", "不看 DCF")]
    pos = {}
    for i, (a, c, t, n) in enumerate(rows):
        q = r + 2 + i; pos[a] = q
        V.cell(q, 1, a); V.cell(q, 2, c if c is not None else "—"); V.cell(q, 3, t or "=" + w(f"B{q}")); V.cell(q, 4, f"=C{q}/px-1"); V.cell(q, 5, "=" + REC5(f"D{q}")); V.cell(q, 6, n)
        V.cell(q, 2).number_format = "0.00"; V.cell(q, 3).number_format = "#,##0"; V.cell(q, 4).number_format = "0.0%"
    RD = wb["README"]
    c = next((RD.cell(q, 1) for q in range(1, RD.max_row + 1) if str(RD.cell(q, 1).value or "").startswith('="投資建議「"')), None)
    if c is None: return   # 敏感度與另一側讀數建置沒有白話列
    n = pos["現況：現價倍數 ÷ 同業中位數"]
    c.value += f'&"係數改用現況（"&TEXT(Val!B{n},"0.00")&"）時 "&TEXT(Val!C{n},"#,##0")&" 歐元（"&TEXT(Val!D{n},"+0.0%;-0.0%")&"，評等"&Val!E{n}&"）。"'

# 0.9 節額外試算的同業：代號 -> (名稱, 11-20 收盤, 未來 12 個月 EPS, 說明)；倍數由每週換價 hook 換成最新收盤（px_inputs.json）
EXTRA = {"6920.T": ("Lasertec", 30250.0, 1118.17, "倍數＝收盤 ÷ 1,118.17 日圓（10 月 23 日共識，10 月 30 日財報前；查不到財報後的共識）")}


def peer_block(wb):
    """Val 頁末 0.9：同業逐家剔除或加入時，中位數與相對倍數係數一起重算的目標價與評等（全部公式；只列出，不進加權）。"""
    import csv
    from openpyxl.styles import Font
    V = wb["Val"]
    lab = lambda p, start=1: next(r for r in range(start, V.max_row + 1) if str(V.cell(r, 1).value or "").strip().startswith(p))
    dcf, eps = f"$B${lab('DCF 目標價（情境加權）')}", f"$B${lab('12 個月後的前瞻 EPS（情境加權）')}"
    h2 = lab("0.2 Comparable"); q = {}
    for r in range(h2 + 2, h2 + 14):
        if str(V.cell(r, 1).value or "").strip() == "同業前瞻 P/E 中位數": break
        q[V.cell(r, 2).value] = r
    h5 = lab("0.5 相對倍數調整"); o = next(r for r in range(h5, h5 + 12) if str(V.cell(r, 3).value or "") == "本公司"); hr = {}
    r = o + 1
    while str(V.cell(r, 3).value or "") == "同業": hr[V.cell(r, 2).value] = r; r += 1
    assert set(hr) == set(q), (hr, q)
    lo, hi = f"$B${lab('夾值下限', h5)}", f"$B${lab('夾值上限', h5)}"
    r = V.max_row + 3
    V.cell(r, 1, "0.9 同業取捨的並列（v0.4 起；中位數與相對倍數係數一起重算；只列出，不進加權）").font = Font(bold=True)
    for i, t in enumerate(("讀法", "同業前瞻本益比中位數", "係數", "目標價", "相對現價", "評等", "說明")): V.cell(r + 1, 1 + i, t).font = Font(bold=True)
    x0 = r + 2 + 1 + len(q) + len(EXTRA) + 2   # 額外同業的資料列放在表下
    V.cell(x0 - 1, 1, "額外試算的同業（不在基準名單）").font = Font(bold=True)
    xr = {}
    hist = {}
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    for d in csv.DictReader(open(os.path.join(root, "tools", "data", "fwd_mult_hist.csv"), encoding="utf-8")):
        if d["metric"] == "PE" and 2017 <= int(d["year"]) <= 2026 and d["value"]: hist.setdefault(d["ticker"], []).append(float(d["value"]))
    for i, (t, (nm, px, e, note)) in enumerate(EXTRA.items()):
        a = x0 + i; xr[t] = a; assert len(hist[t]) >= 7, (t, len(hist[t]))
        V.cell(a, 1, nm); V.cell(a, 2, t); V.cell(a, 3, round(px / e, 4)); V.cell(a, 4, "=MEDIAN(" + ",".join(repr(v) for v in hist[t]) + ")"); V.cell(a, 5, note)
    rows = [("基準名單", list(q), [])] + [("拿掉" + str(V.cell(q[t], 1).value).split("（")[0], [k for k in q if k != t], []) for t in q] + [("加入" + EXTRA[t][0], list(q), [t]) for t in EXTRA]
    for i, (a, ks, ex) in enumerate(rows):
        k = r + 2 + i
        V.cell(k, 1, a)
        V.cell(k, 2, "=MEDIAN(" + ",".join([f"C{q[t]}" for t in ks] + [f"C{xr[t]}" for t in ex]) + ")")
        V.cell(k, 3, f"=MIN(MAX($P${o}/MEDIAN(" + ",".join([f"P{hr[t]}" for t in ks] + [f"D{xr[t]}" for t in ex]) + f"),{lo}),{hi})")
        V.cell(k, 4, f"=tp_w_dcf*{dcf}+(1-tp_w_dcf)*{eps}*B{k}*C{k}"); V.cell(k, 5, f"=D{k}/px-1"); V.cell(k, 6, "=" + REC5(f"E{k}"))
        V.cell(k, 7, "進加權的就是這一列" if i == 0 else "")
        for c, f in ((2, "0.0"), (3, "0.00"), (4, "#,##0"), (5, "0.0%")): V.cell(k, c).number_format = f
    RD = wb["README"]   # 白話列：在門檻上（另一種合理讀法的評等不同時）
    c = next((RD.cell(q0, 1) for q0 in range(1, RD.max_row + 1) if str(RD.cell(q0, 1).value or "").startswith('="投資建議「"')), None)
    if c is None: return
    n = lab("最近一年", lab("0.8 相對倍數係數"))
    c.value += f'&"係數改用最近一年（"&TEXT(Val!B{n},"0.00")&"）是 "&TEXT(Val!C{n},"#,##0")&" 歐元，評等"&Val!E{n}&IF(Val!E{n}<>Val!E{n-2},"；在門檻上，不宜單獨作為方向依據。","。")'


OLD037 = ("v0.3.7（2026-11-21）：現價與同業報價改 2026 年 11 月 20 日收盤（工作單 px1120）。現價 1,338.8 → 1,168.00；同業前瞻 P/E 中位數 25.22 → 22.15；"
          "加權目標價 1,403.92 → 1,265.41；上檔空間 +4.9%（中立）→ +8.3%（中立）。共識 EPS、rf、β、ERP、預測匯率、營運假設與情境權重不變；"
          "未換價同業：無（本表同業皆在收盤資料內）。其餘內容同 v0.3.6")


def freeze(wb):
    """歷史版本列原本是活公式，每週換價後會把現在的目標價寫成 v0.3.7 的結果；凍結成當時的數字。"""
    RD = wb["README"]; n = 0
    for r in range(1, RD.max_row + 1):
        v = RD.cell(r, 1).value
        if isinstance(v, str) and v.startswith("=") and "v0.3.7（2026-11-21）" in v:
            i = v.index("v0.3.7（2026-11-21）")
            head = "".join(re.findall(r'"((?:[^"]|"")*)"', v[1:i] + '"')).replace('""', '"') if i > 2 else ""
            RD.cell(r, 1).value = head + OLD037; n += 1
    return n


def apply(wb):
    V = wb["Val"]
    IN = wb["In"]
    r = next(r for r in range(1, IN.max_row + 1) if IN.cell(r, 1).value == "px")
    IN.cell(r, 8).value = "Yahoo Finance 日線收盤；收盤日見左方項目名稱，每週換價時自動更新（markets/prices/closes_latest.csv）"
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
    peer_block(wb)
    print('freeze README', freeze(wb))
    import sys
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
    import ver_note
    return f"v040_post：同業 {done} 家；" + ver_note.apply(wb, prev=PREV, ver=VER, built=DATE, note=NOTE, short=SHORT) + "；" + ver_note.apply(wb, prev=VER, ver=VER2, built=DATE2, note=NOTE2, short=SHORT2)
