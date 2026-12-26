"""記憶體個股閱讀頁共用程式 v1.0（三星電子、SK 海力士；從底層資料重做；重點優先、明細收合）。
資料：company-models <公司>/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
記憶體模型和其他硬體模型的差別：同業比較用股價淨值比；營收由「合約價指數 × 位元」推導；量（HBM 出貨）只影響營收的一小塊。"""
import sys
from hwfam import *


class MM(M):
    """PL 的三情境列與分部推導（只有基準情境）位置和硬體模型不同，改寫讀取。"""

    def summ(self, fig, scen, label, cols="CDEFG"):
        ys = [f"FY{2025 + i}" for i in range(len(cols))]
        if label in ("營收", "淨利"):
            j = self.r("PL", f"{label}（情境 {scen}")
            return self.row(fig, f"{label}（情境 {scen}）", "PL", j, cols, ys)
        if label == "EPS":
            j = self.r("PL", f"EPS（情境 {scen}")
            hdr = self.r("PL", "項目", exact=True)
            je = self.r("PL", "EPS", after=hdr, before=hdr + 22)
            e25 = self.N(fig, "EPS 實績 FY2025", "PL", f"E{je}")
            return [e25] + self.row(fig, f"EPS（情境 {scen}）", "PL", j, "DEFG", ys[1:])
        raise KeyError(label)

    def blk(self, fig, scen, label, cols="DEFG", nth=0, exact=False):
        assert scen == "B"
        top = self.r("PL", "分部營收推導")
        j = self.r("PL", label, after=top, before=top + 30, nth=nth, exact=exact)
        return self.row(fig, f"{label}（基準）", "PL", j, cols, [f"FY{2026 + i}" for i in range(len(cols))])


def build(name, relglob, title, code, argv, unit="韓元", munit="兆韓元", cur="韓元", gaap="K-IFRS", fy_txt="會計年度＝日曆年；", repl=(), cal_tag="", fyq=False, hook=None):
    m = MM(name, relglob, unit=unit, munit=munit)
    m.tor_n = 45
    N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
    un, px, tp = m.unit, m.px, m.tp
    Y = ["2026", "2027", "2028", "2029"]

    dpi = m.blk("表1", "B", "一般 DRAM 年均合約價指數")
    npi = m.blk("表1", "B", "NAND 年均合約價指數")
    hbit = m.blk("表1", "B", "HBM 出貨位元")
    hpx = m.blk("表1", "B", "HBM 單價")
    hsh = m.blk("表1", "B", "本公司 HBM 營收市占")
    dram = m.blk("圖6", "B", "一般 DRAM 營收", exact=True)
    hbm = m.blk("圖6", "B", "HBM 營收", exact=True)
    nand = m.blk("圖6", "B", "NAND 營收", exact=True)
    nonm = m.blk("圖6", "B", "非記憶體事業營收", exact=True)
    rev = m.blk("圖6", "B", "合併營收")
    hshr = m.blk("圖6", "B", "HBM ÷ 營收", exact=True)
    eA, eB, eC = m.eps3()
    oth = m.blk("圖6", "B", "其他營收", exact=True)
    has_non = max(nonm) > 0
    pe27 = calc("表1", "現價 ÷ 2027 年每股盈餘（基準）", px / eB[2], f"{m.px_cell} ÷ PL EPS（情境 B）FY2027")
    pe28 = calc("表1", "現價 ÷ 2028 年每股盈餘（基準）", px / eB[3], f"{m.px_cell} ÷ PL EPS（情境 B）FY2028")
    d28 = calc("表1", "一般 DRAM 合約價指數 2028 ÷ 2027 − 1", dpi[2] / dpi[1] - 1, "PL 分部推導 一般 DRAM 年均合約價指數")
    n28 = calc("表1", "NAND 合約價指數 2028 ÷ 2027 − 1", npi[2] / npi[1] - 1, "PL 分部推導 NAND 年均合約價指數")
    CY = "日曆年" if fyq else ""
    fyx = ""
    if fyq:   # 會計年度約為前一年第四季到當年第三季：模型的營收引擎用這個平均（Y 頁）
        av = lambda row, cs: sum(m.N("表1", f"Path 季指數 {c}{row}", "Path", f"{c}{row}") for c in cs) / len(cs)
        fd28 = calc("表1", "一般 DRAM 會計年度均價比 FY2028 − 1", av(5, "NOPQ") / av(5, "JKLM") - 1, "AVERAGE(Path!N5:Q5) ÷ AVERAGE(Path!J5:M5) − 1")
        fn28 = calc("表1", "NAND 會計年度均價比 FY2028 − 1", av(9, "NOPQ") / av(9, "JKLM") - 1, "AVERAGE(Path!N9:Q9) ÷ AVERAGE(Path!J9:M9) − 1")
        fd27 = calc("表1", "一般 DRAM 會計年度均價比 FY2027 − 1", av(5, "JKLM") / av(5, "FGHI") - 1, "AVERAGE(Path!J5:M5) ÷ AVERAGE(Path!F5:I5) − 1")
        fyx = f"；這是日曆年平均，換成會計年度（前一年第四季到當年第三季）平均，FY2028 一般 DRAM 是 {spct(fd28, 0)}、NAND {spct(fn28, 0)}（FY2027 一般 DRAM {spct(fd27, 0)}），模型算會計年度營收用的是這個比（本頁計算）"
    e28 = calc("表1", "基準每股盈餘 2028 ÷ 2027 − 1", eB[3] / eB[2] - 1, "PL EPS（情境 B）")
    r28 = calc("圖6", "基準營收 2028 ÷ 2027 − 1", rev[2] / rev[1] - 1, "PL 分部推導 合併營收")

    # 圖 1 的補充讀法：敏感度表裡影響最大的兩個營運單項＋只看保守情境的現金流折現
    extra = m.auto_extra(2) + [("只看保守情境的現金流折現（不加同業比較）", m.dcfS[2])]
    cons_up = calc("圖1", "保守情境現金流折現相對現價", U(m.dcfS[2]), "Val 保守情境現金流折現 ÷ 現價 − 1")
    props = [[f"一般 DRAM 合約價（{CY}年均指數）", f"2026 年 {fmt(dpi[0], 2)} → 2027 年 {fmt(dpi[1], 2)} → 2028 年 {fmt(dpi[2], 2)}（{spct(d28, 0)}）→ 2029 年 {fmt(dpi[3], 2)}", "模型的情境路徑（模型註明參照券商預估換算，不是公司揭露）；2028 年回落是情境設定" + fyx],
             [f"NAND 合約價（{CY}年均指數）", f"2026 年 {fmt(npi[0], 2)} → 2027 年 {fmt(npi[1], 2)} → 2028 年 {fmt(npi[2], 2)}（{spct(n28, 0)}）", "模型的情境路徑，同上"],
             ["HBM 市場出貨（量）" + cal_tag, f"2026 年 {fmt(hbit[0], 1)} → 2027 年 {fmt(hbit[1], 1)} → 2028 年 {fmt(hbit[2], 1)} EB", "讀自上游 Siliconomics；受資料中心部署量影響的就是這一項"],
             ["HBM 單價" + cal_tag, f"2026 年 {fmt(hpx[0], 1)} → 2027 年 {fmt(hpx[1], 1)} → 2028 年 {fmt(hpx[2], 1)} 美元／GB", "2026、2027 年模型註明參照券商預估；2028 年的變動是假設"],
             [f"{name}的 HBM 營收市占" + cal_tag, f"2026 年 {pct(hsh[0], 0)} → 2027 年 {pct(hsh[1], 0)} → 2028 年 {pct(hsh[2], 0)}", "讀自上游 Siliconomics"],
             ["估值", f"現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍、2028 年的 {fmt(pe28, 1)} 倍", f"同業比較用股價淨值比，並按歷史倍數乘上 {fmt(m.rm, 2)}（表 3）"]]
    cons_txt = (f"只看保守情境的現金流折現是 {fmt(m.dcfS[2], 0)} {un}，仍比現價高 {pct(cons_up, 0)}。" if cons_up > 0 else f"只看保守情境的現金流折現是 {fmt(m.dcfS[2], 0)} {un}，比現價低 {pct(-cons_up, 0)}。")
    sec1 = m.sec1(f"模型的命題：{name}的獲利跟著記憶體合約價走。模型的路徑是合約價 2026、2027 年上漲（2027 年是預估）、2028 年回落；HBM（高頻寬記憶體，AI 加速器用）占營收 2026 年 {pct(hshr[0], 0)}、2028 年 {pct(hshr[2], 0)}，受資料中心部署量影響的是這一塊。" + fy_txt + "金額為" + cur.split("；")[0] + "。", props,
                  f"核心問題：合約價回落以後還能賺多少、現價已經反映了多少。<b>基準情境每股盈餘 2027 年 {fmt(eB[2], 0)} → 2028 年 {fmt(eB[3], 0)} {un}（{spct(e28, 0)}）</b>；現價是 2027 年的 {fmt(pe27, 1)} 倍、2028 年的 {fmt(pe28, 1)} 倍。",
                  extra=extra, c1_more=("" if rating(cons_up) != m.rate else cons_txt) + "圖上兩個「營運單項」畫的是影響較大的那一側；另一側見圖 3。", t1_how="表上的路徑是模型的情境設定；模型說明頁註明基準路徑參照券商與研究機構的預估（利害關係方的資料），不是公司揭露。")
    # v2.0：論述併入命題與核心問題（圖 1＝現價相當於哪個情境；表 1＝看多／看空的理由與證據）
    A_, B_, C_ = m.dcfS
    if px < C_: pos, pos2 = "比保守情境的現金流價值還低", f"比保守情境低 {pct(1 - px / C_, 0)}"
    elif px < B_: pos, pos2 = "落在保守與基準情境之間", f"比保守情境高 {pct(px / C_ - 1, 0)}、比基準情境低 {pct(1 - px / B_, 0)}"
    elif px < A_: pos, pos2 = "落在基準與樂觀情境之間", f"比基準情境高 {pct(px / B_ - 1, 0)}、比樂觀情境低 {pct(1 - px / A_, 0)}"
    else: pos, pos2 = "比樂觀情境的現金流價值還高", f"比樂觀情境高 {pct(px / A_ - 1, 0)}"
    bull = m.up > 0
    pb_own = calc("表1", "現價 ÷ 12 個月後前瞻每股淨值（模型）", px / m.eps_ntm, f"{m.px_cell} ÷ Val 12 個月後的前瞻每股淨值")
    jp = r("Val", "同業前瞻 P/B 中位數"); pb_peer = N("表1", "同業前瞻股價淨值比中位數", "Val", f"B{jp}")
    jq = r("Q", "記憶體營業利益")
    qcols = [c for c in "BCDEFGHI" if isinstance(m.raw("Q", f"{c}3"), str) and not m.raw("Q", f"{c}3").endswith("E") and "合計" not in m.raw("Q", f"{c}3") and isinstance(m.raw("Q", f"{c}{jq}"), (int, float))]
    qc = qcols[-1]; qp = "BCDEFGHI"["BCDEFGHI".index(qc) - 4]
    qn, qn0 = S("表1", "最近實績季", "Q", f"{qc}3"), S("表1", "一年前同季", "Q", f"{qp}3")
    op1, op0 = N("表1", f"記憶體營業利益 {qn}", "Q", f"{qc}{jq}"), N("表1", f"記憶體營業利益 {qn0}", "Q", f"{qp}{jq}")
    opm1 = N("表1", f"記憶體營業利益率 {qn}", "Q", f"{qc}{jq + 1}")
    est = "（公司不揭露記憶體營業利益，這是模型由部門數字推算）" if any("不揭露記憶體營業利益" in str(m.raw("Q", f"A{k}")) for k in range(16, 20)) else ""
    hm27 = calc("表1", "HBM 市場出貨 2027 ÷ 2026", hbit[1] / hbit[0], "PL 分部推導 HBM 出貨位元")
    ways = [("現金流折現：樂觀情境", A_), ("現金流折現：基準情境", B_), ("現金流折現：保守情境", C_), ("同業比較（股價淨值比）", m.tp_cadj), ("模型目標價（加權）", tp)]
    c0 = card("c0", "圖 1｜本頁最重要的一張", "現在的股價，相當於模型的哪一個情境？",
              f"<b>現價 {fmt(px, m.pd)} {un}{pos}（{pos2}）。</b>三個情境都已經假設合約價在 2028 年回落（基準：一般 DRAM {spct(fd28 if fyq else d28, 0)}），差別在回落多深、HBM 賣多少。" + (("所以看多不需要價格一直漲，只需要回落不比保守情境更糟。" if px < C_ else "所以看多不需要價格一直漲；但保守情境成真的話，現價就沒有便宜可言，上檔來自基準與樂觀情境。") if bull else "所以現價要成立，需要接近樂觀情境的價格與 HBM 路徑。"),
              hbar_chart(ways, un, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(px, f"現價 {fmt(px, m.pd)}"), ml=260),
              "三個情境的現金流折現是各情境 12 個月後的每股價值；同業比較＝同業前瞻股價淨值比中位數 × 歷史相對倍數 × 12 個月後前瞻每股淨值。長條顏色＝該數字對現價的評等。", f"Val!B{m.dcfS_row}:D{m.dcfS_row}；Val 目標價區。")
    T1 = [["① 方向：AI 加速器要用 HBM，只要 AI 建置持續就會成長", f"HBM 市場出貨 2026 → 2027 年 {fmt(hm27, 2)} 倍；{name} HBM 營收市占 2027 年 {pct(hsh[1], 0)}；HBM 占營收 2028 年 {pct(hshr[2], 0)}", "顆數與市占讀自上游 Siliconomics（券商與研究機構預估）；量換成資料中心層較低的讀數，目標價只變動 " + spct(m.alt_d), "成立，但 HBM 只是營收的一部分"],
          ["② 現在賺多少：已公布的獲利", f"2027 年基準每股盈餘 {fmt(eB[2], 0)} {un}；現價是它的 {fmt(pe27, 1)} 倍", f"{qn} 記憶體營業利益 {fmt(op1, 1)} {m.munit}（一年前 {fmt(op0, 1)}），利益率 {pct(opm1, 0)}{est}", "已公布的數字支持模型的 2026–2027 年"],
          ["③ 之後會掉多少：模型已假設 2028 年回落", f"一般 DRAM 合約價指數 {spct(fd28 if fyq else d28, 0)}、NAND {spct(fn28 if fyq else n28, 0)}；每股盈餘 2028 年 {spct(e28, 0)}", "沒有可對照的遠期價格；路徑是模型參照券商預估設的情境", "承重假設，沒有實證；看圖 1 的保守情境"],
          ["④ 市場怎麼定價", f"現價{pos}；現價是模型 12 個月後前瞻每股淨值的 {fmt(pb_own, 2)} 倍", f"記憶體同業前瞻股價淨值比中位數 {fmt(pb_peer, 2)} 倍（同業用各自的共識淨值，口徑和左欄不同，只看方向）", ("市場比模型的保守情境還悲觀" if px < C_ else "市場定價接近模型的保守情境" if px < B_ else "市場定價已接近樂觀情境" if px < A_ else "市場定價已超過樂觀情境")]]
    HK = hook(m, dict(px=px, A=A_, B=B_, C=C_, pos=pos, pos2=pos2, bull=bull, fd28=(fd28 if fyq else d28), fn28=(fn28 if fyq else n28), e28=e28, eB=eB, pe27=pe27, hsh=hsh, hshr=hshr, hm27=hm27, T1=T1, alt_d=m.alt_d)) if hook else {}   # 公司專屬論述（v2.1；三星、SK 海力士不用）
    T1 = HK.get("T1", T1)
    t1n = tcard("t1", "表 1", ("看多" if bull else "看空") + "的理由拆成四個命題：模型怎麼設、已公布的數字站在哪一邊？",
                HK.get("t1_lead") or f"<b>{'看多不是賭合約價繼續漲' if bull else '看空的是價格，不是生意'}。</b>①②有已公布或上游的數字；③是承重假設；④是市場現在的定價。",
                table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9), HK.get("t1_how") or "季度獲利取自模型的季度頁（轉錄公司財報）；合約價路徑是情境設定。", HK.get("t1_src") or f"Q!{qp}{jq}:{qc}{jq + 1}；PL 分部推導；Val!B{jp}；Coord。")
    assert 'id="c1"' in sec1 and "表 1" in sec1
    k1 = sec1.index('<div', sec1.index("</p>")) if "</p>" in sec1[:sec1.index('id="c1"')] else None
    ic = sec1.rfind("<", 0, sec1.index('id="c1"'))
    sec1 = sec1[:ic] + c0 + t1n + sec1[ic:]
    sec1 = sec1.replace('id="t1"', 'id="t1b"', 2).replace('id="t1b"', 'id="t1"', 1)
    sec1 = sec1.replace(">圖 1<", ">圖 1b<", 1).replace(">表 1<", ">表 1X<", 2).replace(">表 1X<", ">表 1<", 1).replace(">表 1X<", ">表 1b<", 1)
    sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev().replace("2027–2032 年", "2028–2032 年").replace("或每年營收是模型的", "或 2028–2032 年每年營收是模型的").replace("只剩兩條路：", "測過的另外兩項："); sec5 = m.sec_pl(m.eps_take(), gaap=gaap)

    # 圖 6 分部營收（基準，2026–2029；模型只有基準情境的分部推導）
    SEG = [("一般 DRAM", dram), ("HBM", hbm), ("NAND", nand)] + ([("非記憶體事業", nonm)] if has_non else []) + ([("其他", oth)] if max(oth) > 0 else [])
    dd = [(nm, calc("圖6", f"{nm} 營收變動 2027→2028（基準）", ys[2] - ys[1], "PL 分部推導 FY2028 − FY2027")) for nm, ys in SEG]
    inc = calc("圖6", "營收變動 2027→2028（基準）", rev[2] - rev[1], "PL 分部推導 合併營收 FY2028 − FY2027")
    ds = sorted(dd, key=lambda t: t[1])
    sg = lambda v: ("增加 " if v >= 0 else "減少 ") + fmt(abs(v), 0)
    rows6 = [[nm] + [fmt(v, 1) for v in ys] for nm, ys in SEG] + [["營收合計"] + [fmt(v, 1) for v in rev]]
    c6 = card("c6", "圖 6", "營收由哪幾塊組成？2028 年少的是哪一塊？",
              f"基準情境營收 2027 年 {fmt(rev[1], 0)} → 2028 年 {fmt(rev[2], 0)} {m.munit}（{spct(r28, 0)}）。<b>少的是{ds[0][0]}（{sg(ds[0][1])}）與{ds[1][0]}（{sg(ds[1][1])}）</b>，原因是合約價指數回落；HBM {sg(dict(dd)['HBM'])}。HBM 占營收 2026 年 {pct(hshr[0], 0)} → 2028 年 {pct(hshr[2], 0)}。",
              bar_chart(Y, [{"name": nm, "y": ys} for nm, ys in SEG], m.munit, stacked=True) + fold(table([m.munit] + Y, rows6), "展開分部營收表"),
              "一般 DRAM 與 NAND＝前一年營收 ×（1＋位元成長）× 年均合約價指數比" + ("（年均＝會計年度平均，與表 1b、圖 8 的日曆年指數不同）" if fyq else "") + "；HBM＝市場出貨位元 × 單價 × 本公司營收市占 × 匯率。模型的損益頁只對基準情境列出分部推導；2026 年含已公布各季與第四季估計。" + ("非記憶體事業是固定輸入（假設）。" if has_non else ""),
              "PL 分部營收推導（情境 B）各營收列與合併營收列。")
    # 圖 7 量：HBM 出貨，模型基準 對 資料中心層錨定
    jb = r("Coord", "現行基準讀數：情境 B 出貨位元"); jw = r("Coord", "另一側讀數：情境 B 出貨位元")
    vb = m.row("圖7", "HBM 出貨（模型基準）", "Coord", jb, "CDEF", Y); vw = m.row("圖7", "HBM 出貨（資料中心層讀數）", "Coord", jw, "CDEF", Y)
    vr = calc("圖7", "資料中心層讀數 ÷ 基準（2028）", vw[2] / vb[2], "Coord 另一側讀數出貨 ÷ 現行基準出貨 CY2028")
    c7 = card("c7", "圖 7", "「量」：HBM 出貨換成較低的讀數，差多少？",
              f"2028 年 HBM 市場出貨：模型基準 {fmt(vb[2], 1)} EB，按資料中心層讀數是 {fmt(vw[2], 1)} EB（基準的 {fmt(vr, 2)} 倍）。<b>HBM 占營收 {pct(hshr[2], 0)}（2028 年），量換低後目標價變動 {spct(m.alt_d)}</b>（{fmt(m.tp_alt, 0)} {un}，{m.rate_alt}）。",
              line_chart(Y, [{"name": "模型基準", "y": vb, "color": C[0], "label_pts": [1, 2, 3]}, {"name": "資料中心層讀數", "y": vw, "color": C[2], "dash": True, "label_pts": [1, 2, 3]}], "EB", ymin=0),
              "HBM 需求位元＝加速器顆數 × 每顆 GB；另一側讀數是 2027–2029 年把需求乘上資料中心層對晶片層的比值，出貨取需求與供給較小者，其他假設不變。圖上是基準情境的出貨；目標價的讀數是基準與保守情境同乘、樂觀不變後整本重算。",
              f"Coord!C{jb}:F{jw}；Coord 加權目標價列。")
    shn = m.isv["股數（百萬股）"]
    sh_txt = f"模型的股數逐年減少：2026 年 {fmt(shn[3], 0)} → 2028 年 {fmt(shn[5], 0)} 百萬股（推論：來自把自由現金流用於買回股票的股東回饋假設；敏感度表有「股東回饋占自由現金流比例」一項），每股盈餘的成長因此高於淨利的成長。"
    sec5 = sec5.replace("2026 年含已公布各季實績與第四季估計。", "2026 年含已公布各季實績與第四季估計。" + sh_txt, 1)
    sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + c7

    # 專屬：合約價、三情境營收、哪一條收入線最要緊
    c8 = card("c8", "圖 8", "合約價指數：模型假設 2028 年回落多少？",
              f"基準情境一般 DRAM {CY}年均合約價指數 2027 年 {fmt(dpi[1], 2)} → 2028 年 <b>{fmt(dpi[2], 2)}（{spct(d28, 0)}）</b>；NAND {fmt(npi[1], 2)} → {fmt(npi[2], 2)}（{spct(n28, 0)}）{fyx}。這條價格路徑是模型的情境設定；2028 年營收減少的主要是這兩塊（圖 6）。",
              line_chart(Y, [{"name": "一般 DRAM", "y": dpi, "color": C[0], "label_pts": [0, 1, 2, 3]}, {"name": "NAND", "y": npi, "color": C[1], "label_pts": [0, 1, 2, 3]}], "指數", ymin=0),
              "年均合約價指數取自模型的價格路徑頁（基準情境）；指數的基期見模型，這裡看的是年對年的變化。", "PL 分部營收推導的兩條年均合約價指數列。")
    c9 = m.scen3("c9", "圖 9", "營收：三個情境差多少？", "營收", m.munit, src="summ", cols="CDEFG", d=0,
                 how="2026、2027 年三個情境幾乎相同（2026 年是錨點）；2028 年起主要差在合約價路徑與 HBM。情境設定見模型說明頁。")
    j0 = r("Sens", "2028 B") if m.has("Sens", "2028 B") else r("Sens", "FY2028 B")
    opb = N("圖10", "2028 基準營業利益", "Sens", f"D{j0}")
    items = []
    for k in (1, 3, 5):
        lab = S("圖10", f"收入線變動標籤 {k}", "Sens", f"B{j0 + k}")
        v = N("圖10", f"營業利益相對基準：{lab}", "Sens", f"E{j0 + k}")
        items.append((lab.split("（")[0].replace("−", "減 "), v * 100))
    items = [(a.replace("收入 減", "收入減"), b) for a, b in items]
    big = min(items, key=lambda t: t[1])
    c10 = card("c10", "圖 10", "2028 年的記憶體營業利益最怕哪一條收入線變動？",
               f"以基準情境 2028 年記憶體營業利益 {fmt(opb, 0)} {m.munit}為準：<b>{big[0]}，營業利益 {spct(big[1] / 100, 1)}</b>。" + "；".join(f"{a} → {spct(b / 100, 1)}" for a, b in items if a != big[0]) + "。注意三項的變動幅度不同（見各列名稱）。",
               hbar_chart([(a, b) for a, b in items], "%", color=C[2]),
               "模型一次只改一條收入線的營收，重算該年記憶體事業的營業利益（不是合併營業利益）。HBM 的變動可以是價格或份額。", f"Sens!B{j0}:E{j0 + 6}。")
    sec7 = sec("s7", f"7　{name}專屬：合約價循環與收入線") + c8 + c9 + c10
    sec8 = m.sec_recon()
    inval = m.std_inval() + ["<b>營運面</b>：一般 DRAM 與 NAND 合約價是否如模型假設在 2028 年回落、回落多少；HBM 單價與市占。", "<b>每季可觀察</b>：合約價報價、公司法說的位元出貨與平均售價、HBM 供貨進度。"]
    limits = [sh_txt, "合約價路徑是模型假設，沒有可對照的遠期市場價格；基準情境 2028 年營收減少的主要是一般 DRAM 與 NAND 兩塊（圖 6）。", "模型的損益頁只對基準情境列出分部推導；樂觀與保守情境在該頁只有營收、淨利、每股盈餘。",
              f"同業比較用股價淨值比，乘上 12 個月後的前瞻每股淨值 {fmt(m.eps_ntm, 0)} {un}（模型取 2028 年底、情境加權，含模型預估的 2027、2028 年獲利累積）。" + ("模型註明：三星是集團公司，純記憶體同業的倍數沒有扣集團折價。" if "集團折價" in str(m.raw("Val", f"E{r('Val', '同業前瞻 P/B 中位數')}")) else ""), "模型把 2027 年以後的量標為「對帳中」（上游兩層還沒對齊）。"]
    pend = m.std_pend()
    sec9 = m.sec_data(inval, pend, limits).replace("圖 1 列出", "圖 1b 列出")
    why = "看多" if bull else "看空"
    banner = (f"<p>{name}現價 {fmt(px, m.pd)} {un}（{m.px_date}），模型加權目標價 <b>{fmt(tp, m.pd)} {un}（{spct(m.up)}）</b>，{m.rate}。現價{pos}，而模型三個情境都已經假設合約價在 2028 年回落。</p>")
    obs = [m.std_obs([])[0],
           f"<b>為什麼{why}：現價{pos}。</b>現金流折現樂觀 {fmt(A_, m.pd)}、基準 {fmt(B_, m.pd)}、保守 {fmt(C_, m.pd)} {un}；" + ("看多不需要合約價繼續漲。" if bull else "現價要接近樂觀情境才成立。"),
           f"<b>證據：</b>{qn} 記憶體營業利益 {fmt(op1, 1)} {m.munit}（一年前 {fmt(op0, 1)}）{est}；現價是 2027 年基準每股盈餘的 {fmt(pe27, 1)} 倍。",
           f"<b>承重假設是 2028 年回落多深。</b>基準：一般 DRAM 合約價 {spct(fd28 if fyq else d28, 0)}、每股盈餘 {spct(e28, 0)}；沒有實證。量（HBM）換低，目標價只變動 {spct(m.alt_d)}。",
           "<b>最需要觀察：</b>每季合約價報價是否比模型路徑更早、更深回落；HBM 單價與市占；公司法說的位元出貨與售價。"]
    if HK.get("edge"): banner = banner.replace("<p>", "<p>" + HK["edge"], 1)
    if HK.get("banner"): banner = HK["banner"]
    if HK.get("obs"): obs = [obs[0]] + HK["obs"]
    if HK.get("c0_add"): c0x = HK["c0_add"]; sec1 = sec1.replace("所以現價要成立，需要接近樂觀情境的價格與 HBM 路徑。", c0x, 1) if "所以現價要成立，需要接近樂觀情境的價格與 HBM 路徑。" in sec1 else sec1
    body = sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9
    for x, y in repl:
        assert x in body, x
        body = body.replace(x, y)
    m.finish(f"{title}（{code}）個股閱讀頁", f"金額：{cur}", banner, m.std_tiles(), obs, body, argv)
