"""雲端大廠個股閱讀頁 v1.0（Amazon、Microsoft、Alphabet；從底層資料重做；重點優先、明細收合）。
資料：company-models 各公司 dist 的個股模型活頁簿（計算程式輸出）、markets/prices/closes_latest.csv。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 hyper.py <amzn|msft|googl> 輸出.html 清單.json"""
from bk import *

UN, MU = "美元", "十億美元"
SC = ["樂觀", "基準", "保守"]


def recon_amzn(k):
    out = []
    for nm, lab in (("2027 年營收", "FY2027 營收"), ("2027 年每股盈餘（GAAP）", "FY2027 EPS（GAAP）"), ("2027 年資本支出", "FY2027 資本支出"), ("2028 年每股盈餘（GAAP）", "FY2028 EPS（GAAP）")):
        j = k.r("Recon", lab)
        out.append((nm, k.N("表6", f"{nm} 模型基準", "Recon", f"D{j}"), k.N("表6", f"{nm} 共識", "Recon", f"B{j}")))
    return out


def recon_msft(k):
    out = []
    for nm, lab in (("FY2027 營收", "營收 FY2027"), ("FY2027 每股盈餘（模型財報口徑對共識非 GAAP）", "EPS FY2027"), ("FY2027 資本支出（模型公司口徑對共識推定現金口徑）", "資本支出 FY2027"), ("FY2028 每股盈餘（GAAP）", "EPS FY2028")):
        j = k.r("Recon", lab)
        out.append((nm, k.N("表6", f"{nm} 模型基準", "Recon", f"B{j}"), k.N("表6", f"{nm} 共識", "Recon", f"C{j}")))
    return out


def recon_googl(k):
    out = []
    for nm, lab, yr in (("2027 年營收", "營收", "FY2027"), ("2027 年每股盈餘（GAAP）", "EPS（GAAP", "FY2027"), ("2027 年資本支出", "資本支出", "FY2027"), ("2028 年每股盈餘（GAAP）", "EPS（GAAP", "FY2028")):
        j = next(i for i in sorted(k.idx["Recon"]) if str(k.idx["Recon"][i].get("A", "")).strip().startswith(lab) and k.idx["Recon"][i].get("B") == yr)
        out.append((nm, k.N("表6", f"{nm} 模型基準", "Recon", f"D{j}"), k.N("表6", f"{nm} 共識", "Recon", f"F{j}")))
    return out


def extra_msft(k, D):
    """2026-12-25 修正版：頁首與重點觀察用的公司專屬句子（數字全部讀模型）。"""
    N, r, U, f = k.N, k.r, D["U"], fmt
    ai, tot = N("重點", "分部加總企業價值：AI 模組（基準）", "Val", f"C{r('Val', 'EV：AI 基礎設施模組')}"), N("重點", "分部加總企業價值合計（基準）", "Val", f"C{r('Val', '分部加總 EV')}")
    nonai = k.calc("重點", "非 AI 本業占分部加總企業價值", 1 - ai / tot, "1 − AI 模組 ÷ 合計")
    hi, lo = N("重點", "Copilot 每年新增座席多一半的加權目標價", "Sens", f"C{r('Sens', 'Copilot 座席淨增 +50%')}"), N("重點", "Copilot 每年新增座席少一半的加權目標價", "Sens", f"C{r('Sens', 'Copilot 座席淨增 −50%')}")
    own = N("重點", "非 AI 各線改用 Microsoft 自身倍數的加權目標價", "Sens", f"C{r('Sens', '非 AI 各線改用 Microsoft 自身倍數')}")
    ant, apx = N("重點", "Anthropic 持股價值（扣折價）", "In", f"E{r('In', 'ant_v', exact=True)}"), N("重點", "Anthropic 股價", "In", f"E{r('In', 'ant_px', exact=True)}")
    x, w = N("重點", "AI 增量報酬率 FY2029（基準）", "Thesis", f"H{r('Thesis', 'AI 增量 ROIC（評價口徑', nth=1)}"), D["wacc"]
    why = (f"<b>為什麼{D['rate']}：撐住目標價的是本業，不是 AI。</b>分部加總的企業價值有 {pct(nonai, 0)} 來自 Office 訂閱、一般雲端、授權等非 AI 業務；AI 投資在 FY2029 的報酬率 {pct(x, 1)}，還低於資金成本 {pct(w, 1)}。"
           f"Copilot 每年新增座席多一半或少一半，目標價是 {f(hi, 0)} 或 {f(lo, 0)} {UN}：方向一致，但影響不大。")
    return dict(why=why, own=f"非 AI 業務全部改用 Microsoft 自己的倍數是 {f(own, 0)} {UN}（{rating(U(own))}）。", ant=f"持有的 Anthropic 以 {f(apx, 2)} {UN}市價打八折計（大約只夠付處分稅），約 {f(ant, 0)} {MU}；公司沒有公布股數，這是估計。",
                edge=True, event="",
                watch="Azure 年增率（公司指引下一季 49–50%）、Windows 是否如公司所說續減三成多、Copilot 付費座席、資本支出指引。",
                cons="共識是 10 月財報前的數字")


def extra_amzn(k, D):
    N, r, U, f = k.N, k.r, D["U"], fmt
    top = max(j for j in range(1, 400) if str(k.idx["Val"].get(j, {}).get("A", "")).startswith("Val｜情境 B"))
    v = lambda nm, lab: N("重點", nm, "Val", f"C{r('Val', lab, after=top)}")
    ai, aws, ads, rt, tot = v("分部加總企業價值：AWS AI（基準）", "AWS AI：採用 EV"), v("分部加總企業價值：AWS 其他（基準）", "AWS 其他（非 AI 雲端）：EV"), v("分部加總企業價值：廣告（基準）", "廣告：EV"), v("分部加總企業價值：零售本業（基準）", "零售本業"), v("分部加總企業價值合計（基準）", "分部 EV 合計")
    nonai = k.calc("重點", "非 AI 業務占分部加總企業價值", 1 - ai / tot, "1 − AWS AI ÷ 合計")
    s = lambda nm, lab: N("重點", nm, "Sens", f"D{r('Sens', lab)}")
    old = s("AWS 其他起點改回 2025 年增率的加權目標價", "AWS 其他成長起點改回")
    own = s("Anthropic 改用本專案目標價的加權目標價", "Anthropic 改用本專案自己的目標價")
    ant, apx = N("重點", "Anthropic 持股價值（扣折價）", "In", f"E{r('In', 'ant_v', exact=True)}"), N("重點", "Anthropic 股價", "In", f"E{r('In', 'ant_px', exact=True)}")
    sh = N("重點", "稀釋股數", "In", f"E{r('In', 'sh_val', exact=True)}")
    ps = k.calc("重點", "每股含的 Anthropic 持股價值", ant / sh, "持股價值 ÷ 稀釋股數")
    j = r("Recon", "AWS 年增 FY2027"); g27 = N("重點", "AWS 2027 年增（基準）", "Recon", f"D{j}")
    j = r("Recon", "AWS 年增 FY2028"); g28 = N("重點", "AWS 2028 年增（基準）", "Recon", f"D{j}")
    why = (f"<b>為什麼{D['rate']}：撐住目標價的是零售、廣告與一般雲端，不是 AI。</b>這三塊占分部加總企業價值 {pct(nonai, 0)}。AWS 2027、2028 年成長模型用 {pct(g27, 0)}、{pct(g28, 0)}，低於公司說的「兩年都 40% 以上」，是刻意保守。"
           f"AWS 其他的成長起點若改回舊寫法，目標價是 {f(old, 0)} {UN}（{rating(U(old))}）。")
    return dict(why=why, own="", ant=f"持有的 Anthropic 34.8 億股以 {f(apx, 2)} {UN}市價打八折計（大約只夠付處分稅），約 {f(ant, 0)} {MU}，每股約 {f(ps, 0)} {UN}；它也是 AWS 的大客戶，兩邊會一起漲跌。改用本專案自己的 Anthropic 目標價，Amazon 是 {f(own, 0)} {UN}（{rating(U(own))}）。",
                event="已簽約收購 Globalstar（約 109 億美元，預計 2027 年完成），模型沒有計入。",
                watch="AWS 成長能不能守在三成以上、第四季營業利益（公司指引 285–335 億美元）、資本支出指引、Anthropic 股價。",
                cons="共識是 10 月財報後的數字")


CFG = {
    "amzn": dict(extra=extra_amzn, P="Amazon", glob="amazon/dist/*Amazon個股模型_v*.xlsx", code="AMZN", title="Amazon（AMZN）", fy=False, eps_lab="EPS（財報口徑", sens=("D", "E"),
                 tpS="情境目標價（DCF 50%＋分部加總 50%", dcfS="DCF 情境價值推到 12 個月後", sotpS="Comparable（分部加總）情境價值", term="永續價值占 DCF 企業價值", wts=("In", "情境權重 {}（", "B", "E"), wacc="WACC／ke／g",
                 r1=("Val", "讀法 1：加權目標價", "B"), vol=[("量：AI 容量新增速度低案", "MW 速度乘數（三情境同乘）：低"), ("量：AI 容量新增速度高案", "MW 速度乘數（三情境同乘）：高")],
                 seg_sheet="PL", seg=[("北美零售", "North America"), ("國際零售", "International"), ("AWS 的 AI", "AWS AI（命題子列）"), ("AWS 其他", "AWS 其他")], ai=("AWS 的 AI", "AWS AI（命題子列）"),
                 ocf="營運現金流", capex="資本支出（現金，淨額）", recon=recon_amzn,
                 biz="AWS 的 AI 容量（自研晶片 Trainium 加 NVIDIA）出租給客戶；零售與廣告是現金來源",
                 seg_note="AWS 的 AI 是模型的命題子列（在役 AI 容量 × 每單位容量年收入），不是公司揭露的分部；AWS 其他＝AWS 減去它。",
                 inval="AWS 的 AI 營收與營業利益率、每單位 AI 容量的租金相對持有成本的倍數、資本支出指引、零售本業利益率。",
                 limits=["AWS 的 AI 營收、在役 AI 容量與對外出租比例是模型推估，公司沒有這樣揭露。", "自用 AI 的價值是判斷（基準假設價值中性）。", "2026 年淨利含業外的持股評價利益（模型預測期設為 0），2027 年每股盈餘因此比 2026 年低。", "零售的同業倍數由 Walmart 一家決定，而零售占分部加總約三分之一。", "Anthropic 的 34.8 億股含還沒轉換的可轉換票據，轉換受持股上限限制；只算已轉換的股數，評等不變（敏感度表）。持股打八折只對應處分稅，鎖定期與大額賣出的壓價沒有另外打折。"]),
    "msft": dict(extra=extra_msft, P="Microsoft", glob="microsoft/dist/*Microsoft個股模型_v*.xlsx", code="MSFT", title="Microsoft（MSFT）", fy=True, eps_lab="EPS（財報口徑", sens=("C", "E"),
                 tpS="情境目標價（DCF 50%＋SOTP 50%）", dcfS="DCF 情境價值推到 12 個月後", sotpS="分部加總每股價值（目標價時點）", term="永續價值占比", wts=("In", "情境權重 {}", "B", "E"), wacc="WACC／永續成長率",
                 r1=("Sens", "讀法 1（自用 AI 只計成本）", "C"), vol=[("量：AI 容量只照可辨識站點的速度新增", "MW 速度：Epoch 可辨識站點"), ("量：AI 容量新增速度 +20%", "MW 速度 +20%")],
                 seg_sheet="Seg", seg=[("Azure 的 AI", "Azure AI（命題子列）"), ("Azure 其他", "Azure 其他"), ("Microsoft 365 雲端", "Microsoft 365 cloud")], ai=("Azure 的 AI", "Azure AI（命題子列）"),
                 ocf="營業現金流", capex="資本支出合計", recon=recon_msft,
                 biz="AI 能否同時在 Azure（出租算力）與 Microsoft 365（Copilot 應用）變現，撐得起大幅增加的資本支出",
                 seg_note="Azure 的 AI 是模型的命題子列，不是公司揭露的分部。",
                 inval="Azure 的 AI 營收、AI 增量報酬相對資金成本、資本支出指引、買回庫藏股是否放慢。",
                 limits=["Azure 的 AI 營收、Copilot 營收與 AI 容量是模型推估，公司沒有這樣揭露。", "自用 AI 的價值是判斷（基準假設價值中性）；只計成本時目標價低很多。", "持有的 OpenAI 股權按模型設定的估值與比例計入；Anthropic 股數公司沒有公布，是用帳面推估，打八折只對應處分稅。",
                         "Copilot 賣得比參考路徑多會加分，前提是多賣的座席用既有算力就能服務；如果要另買算力，加分會變小。", "保守情境的 AI 模組是負值，和「自用 AI 價值等於成本」不衝突：這個情境的 Copilot 賣得比參考路徑少，而且租金低於持有成本，每多租一單位就虧。", "授權業務 FY2027 後三季都用 −7%，但公司指引只講到下一季，後兩季是延伸假設；Windows 是公司說全年都會這樣。"]),
    "googl": dict(P="Alphabet", glob="alphabet/dist/*Alphabet個股模型_v*.xlsx", code="GOOGL", title="Alphabet（GOOGL）", fy=False, eps_lab="EPS（GAAP 稀釋", sens=("D", "E"),
                  tpS="情境目標價（A／B／C", dcfS="DCF 情境價值推到 12 個月後（主值）", sotpS="分部加總每股價值（主值", term="DCF 終值占 EV", wts=("In", "情境權重 {}", "B", "E"), wacc="WACC（＋wacc_adj",
                  r1=("Val", "讀法 1（自用 AI 只計成本）：目標價", "B"), vol=[("量：AI 容量新增速度低案", "AI MW 新增速度：低"), ("量：AI 容量新增速度高案", "AI MW 新增速度：高")],
                  seg_sheet="PL", seg=[("搜尋與其他", "Google Search & other"), ("YouTube 廣告", "YouTube ads"), ("聯播網", "Google Network"), ("訂閱、平台與裝置", "Google subscriptions"), ("雲端的 AI", "Cloud AI（命題子列）"), ("TPU 系統銷售", "TPU 系統銷售（命題子列）"), ("雲端其他", "Cloud 其他（命題子列）")], ai=("雲端的 AI", "Cloud AI（命題子列）"),
                  ocf="營運現金流", capex="資本支出合計", recon=recon_googl,
                  biz="AI 改變搜尋之後，搜尋的變現能否守住；Google Cloud（含自研晶片 TPU）能否把翻倍的資本支出變成營收",
                  seg_note="雲端的 AI、TPU 系統銷售、雲端其他是模型的命題子列，不是公司揭露的分部。",
                  inval="搜尋營收與每次查詢的變現、Google Cloud 的 AI 營收、資本支出指引與股權發行、自由現金流何時轉正。",
                  limits=["雲端的 AI 營收與 AI 容量是模型推估，公司沒有這樣揭露。", "自用 AI 的價值是判斷（基準假設價值中性）；只計成本時目標價低很多。", "2026 年淨利含權益證券利益，2027 年每股盈餘因此比 2026 年低。"]),
}


def build(key, argv):
    c = CFG[key]
    P = c["P"]
    k = K(P, c["glob"])
    N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
    YP = "FY" if c["fy"] else ""
    yl = lambda y: f"{YP}{y}" + ("" if c["fy"] else " 年")

    def blocks(sh):
        """各情境區塊的頂列（A 欄含「情境 X」且下一列是「項目」）。"""
        out = {}
        for j in sorted(k.idx[sh]):
            a = k.idx[sh][j].get("A")
            if isinstance(a, str) and str(k.idx[sh].get(j + 1, {}).get("A", "")).strip() == "項目":
                mm = re.search(r"情境 ([ABC])", a)
                if mm and mm.group(1) not in out:
                    out[mm.group(1)] = j
        assert set(out) == set("ABC"), (sh, out)
        return out

    def ycols(sh, hdr, y0, y1):
        """表頭列中 FY 年度欄（整年）：回傳 [(欄, 年)]。"""
        out = []
        for col, v in sorted(k.idx[sh][hdr].items(), key=lambda t: (len(t[0]), t[0])):
            mm = re.match(r"FY(20\d\d)", str(v))
            if mm and y0 <= int(mm.group(1)) <= y1:
                out.append((col, int(mm.group(1))))
        return out

    def brow(fig, nm, sh, lab, sc, y0, y1, exact=False):
        top = blocks(sh)[sc]
        nxt = min([t for t in blocks(sh).values() if t > top] + [top + 140])
        yc = ycols(sh, top + 1, y0, y1)
        j = r(sh, lab, after=top, before=nxt, exact=exact)
        return [N(fig, f"{nm} FY{y}（情境 {sc}）", sh, f"{col}{j}") if isinstance(k.raw(sh, f"{col}{j}"), float) else None for col, y in yc], [y for _, y in yc]

    # ───────── 基本數字 ─────────
    jp = r("Val", "現價（")
    px = N("橫幅", "現價（模型用）", "Val", f"B{jp}")
    px_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "現價日", "Val", f"A{jp}")).group(1)
    px2, px2_date = latest_px(P, c["code"])
    if px2_date == px_date:   # 模型已接每週換價（2026-12-17 起）：現價就是最新收盤，不另列「最新」
        px2 = None
    tp = N("橫幅", "加權目標價", "Val", f"B{r('Val', '目標價（DCF 與 Comparable 加權）')}")
    tp_dcf = N("橫幅", "現金流折現目標價", "Val", f"B{r('Val', 'DCF 目標價（情境加權）')}")
    tp_sotp = N("橫幅", "分部加總目標價", "Val", f"B{r('Val', 'Comparable 目標價')}")
    tp_cons = N("橫幅", "市場共識目標價", "Val", f"B{r('Val', '市場共識目標價')}")
    U = lambda v: v / px - 1
    up = calc("橫幅", "上檔（對模型用現價）", U(tp), "加權目標價 ÷ 現價 − 1")
    rate = rating(up)
    assert rate == S("橫幅", "模型投資建議", "Val", f"B{r('Val', '投資建議', exact=True)}")
    if px2:
        up2 = calc("橫幅", "上檔（對最新收盤）", tp / px2 - 1, "加權目標價 ÷ 最新收盤 − 1"); rate2 = rating(up2)
    ver = re.search(r"v\d+\.\d+\.\d+", S("橫幅", "模型版本", "README", "A1")).group(0)
    tpS = row("表2", "情境目標價", "Val", r("Val", c["tpS"]), "BCD", SC)
    dcfS = row("表2", "現金流折現每股（目標時點）", "Val", r("Val", c["dcfS"]), "BCD", SC)
    sotpS = row("表2", "分部加總每股", "Val", r("Val", c["sotpS"]), "BCD", SC)
    termS = row("表2", "永續價值占企業價值", "Val", r("Val", c["term"]), "BCD", SC)
    wsh, wlab, wcol, wval = c["wts"]
    wS = [N("表2", f"情境權重 {s}", wsh, f"{wval}{r(wsh, wlab.format(x), col=wcol)}") for s, x in zip(SC, "ABC")]
    w_dcf = N("表2", "現金流折現權重", "In", f"E{r('In', 'w_dcf', exact=True)}")
    wacc = N("表2", "折現率", "Val", f"B{r('Val', c['wacc'])}")
    jg = r("CF", "收支關卡：自由現金流扣股利（五年合計）")
    gate = row("圖8", "五年自由現金流扣股利", "CF", jg, "BCD", SC)
    gate_span = re.search(r"FY20\d\d–FY20\d\d", " ".join(str(v) for j in range(max(1, jg - 4), jg + 1) for v in k.idx["CF"].get(j, {}).values()))
    gate_span = gate_span.group(0).replace("FY", "") if gate_span and not c["fy"] else (gate_span.group(0) if gate_span else "五年")
    rs, rl, rc = c["r1"]
    tp_r1 = N("圖1", "自用 AI 只計成本的加權目標價", rs, f"{rc}{r(rs, rl)}")

    # ───────── Sens：案例表 ─────────
    tc, ec = c["sens"]
    jh = next(j for j in sorted(k.idx["Sens"]) if str(k.idx["Sens"][j].get("A", "")).strip() in ("驅動", "案例"))
    srows = []
    for j in range(jh + 1, jh + 400):
        d = k.idx["Sens"].get(j, {})
        if not (isinstance(d.get("A"), str) and isinstance(d.get(tc), float) and isinstance(d.get(ec), float)):
            break
        srows.append((d["A"].strip(), j))
    sfind = lambda lab: next(j for a, j in srows if a.startswith(lab))
    stp = lambda fig, nm, lab: N(fig, f"敏感度：{nm} 的加權目標價", "Sens", f"{tc}{sfind(lab)}")
    cases = [("模型目標價（三情境加權）", tp), ("只看樂觀情境", tpS[0]), ("只看保守情境", tpS[2])] + [(nm, stp("圖1", nm, lab)) for nm, lab in c["vol"]]
    for nm, lab in (("折現率低案", "WACC：低"), ("折現率高案", "WACC：高")):
        if any(a.startswith(lab) for a, _ in srows):
            cases.append((nm, stp("圖1", nm, lab)))
    cases += [("自用 AI 只計成本、不計價值", tp_r1), ("只看現金流折現", tp_dcf), ("只看分部加總", tp_sotp)]
    c_up = [calc("圖1", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1") for nm, v in cases]
    c_rate = [rating(u) for u in c_up]
    nv = len(c["vol"])
    vol = list(zip(cases[3:3 + nv], c_up[3:3 + nv], c_rate[3:3 + nv]))
    vol_same = all(rt == rate for _, _, rt in vol)
    flips = [(nm, v, u, rt) for (nm, v), u, rt in zip(cases[1:], c_up[1:], c_rate[1:]) if rt != rate]
    flip_txt = ("圖上會改變評等的讀法：" + "；".join(f"{nm} {fmt(v, 0)} {UN}（{spct(u)}，{rt}）" for nm, v, u, rt in flips) + "。") if flips else "圖上測過的讀法都不改變評等。"

    # ───────── PL、Seg、CF ─────────
    epsS = {}
    for sc, s in zip("ABC", SC):
        epsS[s], YE = brow("圖5", "每股盈餘", "PL", c["eps_lab"], sc, 2025, 2030)
    revB, YR = brow("圖6", "合併營收", "PL", "合併營收", "B", 2025, 2030, exact=True)
    segs = []
    for nm, lab in c["seg"]:
        v, ys = brow("圖6", nm, c["seg_sheet"], lab, "B", 2025, 2030)
        assert ys == YR, (ys, YR)
        segs.append((nm, v))
    i0 = next(i for i in range(len(YR)) if all(v[i] is not None for _, v in segs))
    seg_cut = f"{YR[0]}" + (f"–{YR[i0 - 1]}" if i0 > 1 else "") + " 年模型沒有拆這幾項，圖從 " + f"{YR[i0]} 年畫起。" if i0 else ""
    YR, revB, segs = YR[i0:], revB[i0:], [(nm, v[i0:]) for nm, v in segs]
    rest = [calc("圖6", f"其他 FY{y}（基準）", revB[i] - sum(v[i] for _, v in segs), "合併營收 − 已列各項") for i, y in enumerate(YR)]
    has_rest = max(abs(x) for x in rest) > 0.05
    ai = dict(segs)[c["ai"][0]]
    ocf, YCF = brow("圖7", "營運現金流", "CF", c["ocf"], "B", 2025, 2030)
    capex, _ = brow("圖7", "資本支出", "CF", c["capex"], "B", 2025, 2030)
    fcf, _ = brow("圖7", "自由現金流扣股利", "CF", "自由現金流扣股利", "B", 2025, 2030, exact=True)
    i26, i27, i28 = YR.index(2026), YR.index(2027), YR.index(2028)
    e = epsS["基準"]
    ai_sh = [calc("圖6", f"{c['ai'][0]}占營收 FY{y}", a / b, "該列 ÷ 合併營收") for a, b, y in zip(ai, revB, YR)]
    cx_ocf = [(calc("圖7", f"資本支出 ÷ 營運現金流 FY{y}", a / b, "CF 資本支出 ÷ 營運現金流") if a is not None and b else None) for a, b, y in zip(capex, ocf, YCF)]
    j27c = YCF.index(2027)
    pe27 = calc("表1", f"現價 ÷ FY2027 每股盈餘（基準）", px / e[YE.index(2027)], "現價 ÷ PL 情境 B 每股盈餘")

    if c.get("extra"): calc("橫幅", "現價", px, "＝現價（模型用）；fix_finish.py 讀這一列")
    X = c["extra"](k, dict(U=U, rate=rate, wacc=wacc)) if c.get("extra") else None    # 2026-12-25 修正版（Microsoft、Amazon）的公司專屬句子
    r1_txt = f"拿掉「自用 AI 的價值等於成本」這項，目標價是 {fmt(tp_r1, 0)} {UN}，" + (f"會變{rating(U(tp_r1))}" if rating(U(tp_r1)) != rate else f"仍是{rate}")

    # ───────── 1 命題 ─────────
    thesis = S("表1", "模型命題（原文）", "README", f"A{r('README', '命題：')}").split("：", 1)[1]
    core = S("表1", "核心問題（原文）", "README", f"A{r('README', '核心問題：')}").split("：", 1)[1]
    intro = f"模型的命題（模型原文）：{esc(thesis)} 核心問題：{esc(core)} " + ("會計年度到 6 月底（FY2027＝2026 年 7 月至 2027 年 6 月）；" if c["fy"] else "會計年度＝日曆年；") + "金額為美元。"
    vtxt = "、".join(f"{nm.replace('量：', '')} {fmt(v, 0)} {UN}（{rt}）" for (nm, v), _, rt in vol)
    c1 = card("c1", "圖 1b", "量變了、關鍵假設換掉，評等會變嗎？",
              (f"<b>量怎麼換都不變：{vtxt}。</b>" if vol_same else f"<b>量會影響評等：{vtxt}。</b>") + flip_txt,
              hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 2)}"), ml=300)
              + fold(table(["讀法", f"目標價（{UN}）", "相對現價", "照評等規則"], [[esc(nm), fmt(v, 1), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]), "展開各讀法的目標價與評等"),
              f"長條顏色＝該讀法的評等（相對 {px_date} 收盤 {fmt(px, 2)} {UN}）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。"
              "這裡的「量」是公司自己的 AI 容量新增速度（模型敏感度表的案例，整本重算）；「只看某情境」「只看某方法」取自模型估值頁。「自用 AI 只計成本」＝公司自己用掉的 AI 算力只算成本、不算它帶來的價值（基準假設價值剛好等於成本）。",
              "Val 結論各列；Sens 案例表。")
    props = [[f"{c['ai'][0]}營收", " → ".join(f"{yl(y)} {fmt(v, 1)}" for y, v in zip(YR, ai) if y in (2026, 2027, 2028)) + f" {MU}", f"模型推估（命題子列）；占合併營收 {yl(2026)} {pct(ai_sh[i26], 0)} → {yl(2028)} {pct(ai_sh[i28], 0)}"],
             ["合併營收", " → ".join(f"{yl(y)} {fmt(v, 0)}" for y, v in zip(YR, revB) if y in (2026, 2027, 2028)) + f" {MU}", "各營收線加總"],
             ["資本支出", " → ".join(f"{yl(y)} {fmt(v, 0)}" for y, v in zip(YCF, capex) if y in (2026, 2027, 2028) and v is not None) + f" {MU}", f"{yl(2027)} 是營運現金流的 {pct(cx_ocf[j27c], 0)}"],
             ["資金", f"{gate_span} 自由現金流扣股利合計：樂觀 {fmt(gate[0], 0)}、基準 {fmt(gate[1], 0)}、保守 {fmt(gate[2], 0)} {MU}", "收支關卡口徑；為負代表五年內要靠手上現金、減少買回庫藏股或舉債"],
             ["自用 AI", "基準假設自用 AI 的價值剛好等於成本（價值中性）", f"判斷題；只計成本時目標價 {fmt(tp_r1, 0)} {UN}"],
             ["估值", f"現價是基準情境 {yl(2027)}每股盈餘的 {fmt(pe27, 1)} 倍", f"現金流折現與分部加總各 {pct(w_dcf, 0)}（假設）"]]
    t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
               f"{c['biz']}。<b>基準情境每股盈餘 {yl(2026)} {fmt(e[YE.index(2026)], 2)} → {yl(2028)} {fmt(e[YE.index(2028)], 2)} {UN}</b>；現價是 {yl(2027)}每股盈餘的 {fmt(pe27, 1)} 倍。",
               table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標「推估」「假設」「判斷」的項目沒有公司揭露的對應數字。", "Seg、PL、CF 的情境 B 各列；Val。")
    ways0 = [("現金流折現：樂觀情境", dcfS[0]), ("現金流折現：基準情境", dcfS[1]), ("現金流折現：保守情境", dcfS[2]), ("分部加總（情境加權）", tp_sotp), ("模型目標價（兩法各半）", tp)]
    _A, _B, _C = dcfS
    pos0 = ("比保守情境的現金流價值還低" if px < _C else "落在保守與基準情境的現金流價值之間" if px < _B else "落在基準與樂觀情境的現金流價值之間" if px < _A else "比樂觀情境的現金流價值還高")
    sotp_side = "高於" if tp_sotp > px else "低於"
    c0 = card("c0", "圖 1｜本頁最重要的一張", "現在的股價，相當於模型的哪一個情境？",
              f"<b>現價 {fmt(px, 2)} {UN}{pos0}。</b>現金流折現三個情境是 {fmt(_C, 0)}～{fmt(_A, 0)} {UN}；分部加總 {fmt(tp_sotp, 0)} {UN}，{sotp_side}現價。兩法各半得 {fmt(tp, 0)} {UN}（{spct(up)}），{rate}。只看現金流折現是{rating(U(tp_dcf))}，只看分部加總是{rating(U(tp_sotp))}。",
              hbar_chart(ways0, UN, colors=[RCOL[rating(U(v))] for _, v in ways0], ref=(px, f"現價 {fmt(px, 2)}"), ml=260),
              "三個情境的現金流折現是各情境推到 12 個月後的每股價值；分部加總是各事業用同業倍數估值後加總（情境加權）。長條顏色＝該數字對現價的評等。",
              "Val 的現金流折現情境列、分部加總與目標價區。")
    sec1 = sec("s1", "1　命題與核心問題", intro) + c0 + c1 + t1

    # ───────── 2 估值 ─────────
    c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
              f"現金流折現 {fmt(tp_dcf, 0)}、分部加總 {fmt(tp_sotp, 0)}，各半得 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>。市場共識目標價 {fmt(tp_cons, 0)} {UN}是模型的 {fmt(calc('圖2', '共識目標價 ÷ 模型', tp_cons / tp, '市場共識目標價 ÷ 加權目標價'), 2)} 倍（{X['cons'] if X else '資料日期與現價日不同'}，粗略對照）。",
              hbar_chart([("現金流折現", tp_dcf), ("分部加總", tp_sotp), ("加權目標價", tp), ("市場共識目標價", tp_cons)], UN, colors=[C[0], C[0], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 2)}"), ml=220),
              f"目標價是模型目標日的價值。現金流折現：折現率 {pct(wacc, 1)}，扣掉資本支出後的自由現金流折現，再推到目標日。分部加總：多數事業用同業倍數，AI 那一塊模型另外算（用自身的現金流折現，見模型估值頁）。兩個方法各 {pct(w_dcf, 0)} 是假設。", "Val 結論各列；In 權重。")
    t2 = tcard("t2", "表 2", "三個情境各值多少？",
               f"情境目標價：樂觀 {fmt(tpS[0], 0)}、<b>基準 {fmt(tpS[1], 0)}</b>、保守 {fmt(tpS[2], 0)} {UN}。現金流折現裡，永續價值占企業價值 {pct(termS[1], 0)}（基準）。",
               table(["", "樂觀", "基準", "保守"], [[f"現金流折現每股（{UN}）"] + [fmt(v, 1) for v in dcfS], [f"分部加總每股（{UN}）"] + [fmt(v, 1) for v in sotpS], [f"情境目標價（{UN}）"] + [fmt(v, 1) for v in tpS],
                                                    ["相對現價"] + [spct(calc("表2", f"情境目標價相對現價 {s}", U(v), "情境目標價 ÷ 現價 − 1")) for s, v in zip(SC, tpS)], ["永續價值占企業價值"] + [pct(v, 0) for v in termS], ["情境權重"] + [pct(v, 0) for v in wS]]),
               "情境權重是假設。", "Val 情境各列；In 情境權重。")
    sec2 = sec("s2", "2　估值", "四個目標價對現價。") + c2 + t2

    # ───────── 3 敏感度 ─────────
    grp = {}
    for a, j in srows:
        mm = re.match(r"(.*?)[：:]\s*(低|高)$", a)
        base, side = (mm.group(1), mm.group(2)) if mm else (a, "單")
        grp.setdefault(base.strip(), {})[side] = j
    tv = []
    for base, d in grp.items():
        lo = N("圖3", f"{base} 低", "Sens", f"{ec}{d['低']}") if "低" in d else None
        hi = N("圖3", f"{base} 高", "Sens", f"{ec}{d['高']}") if "高" in d else None
        disp = re.sub(r"（[^）]*）", "", base).replace("Tokenomics IF_HoldEcon", "每 MW 年持有成本").replace("IF_HoldEcon", "每 MW 年持有成本").replace(" IF_NonNV_Out_Trn", "").replace("k_現貨", "現貨租金倍數").strip()[:34]
        if "單" in d:
            one = N("圖3", f"{base}（單一案例）", "Sens", f"{ec}{d['單']}")
            if lo is None and hi is None:
                tv.append((disp, one, None))
            else:
                tv.append((disp + "（模型主案例）", one, None))
        if lo is not None or hi is not None:
            tv.append((disp, lo, hi))
    tv.sort(key=lambda x: -max(abs(x[1] or 0), abs(x[2] or 0)))
    f2 = lambda x: "／".join(spct(v) for v in x[1:] if v is not None)
    edges = sorted([(b, nm) for nm, b in (("強力買進", 0.5), ("買進", 0.25), ("中立", -0.25), ("放空", -0.5))])
    up_edge = next(((b, nm) for b, nm in edges if b > up), None); dn_edge = next(((b, nm) for b, nm in reversed(edges) if b <= up and nm != rate), None)
    lower = {"強力買進": "買進", "買進": "中立", "中立": "放空", "放空": "強力放空"}.get(rate)
    thr_lo = {"強力買進": 0.5, "買進": 0.25, "中立": -0.25, "放空": -0.5}.get(rate)
    upper = {"強力放空": ("放空", -0.5), "放空": ("中立", -0.25), "中立": ("買進", 0.25), "買進": ("強力買進", 0.5)}.get(rate)
    need_up = calc("圖3", "升一級所需的目標價變動", px * (1 + upper[1]) / tp - 1, "現價 ×（1＋門檻）÷ 加權目標價 − 1") if upper else None
    need_dn = calc("圖3", "降一級所需的目標價變動", px * (1 + thr_lo) / tp - 1, "現價 ×（1＋門檻）÷ 加權目標價 − 1") if lower else None
    edge_txt = "評等邊界：" + "；".join(([f"往上到{upper[0]}要 {fmt(px * (1 + upper[1]), 0)} {UN}（目標價多 {pct(need_up, 1)}）"] if upper else []) + ([f"往下到{lower}是跌破 {fmt(px * (1 + thr_lo), 0)} {UN}（少 {pct(-need_dn, 1)}）"] if lower else [])) + "。"
    cross = [f"{x[0]}（{spct(v)}）" for x in tv for v in x[1:] if v is not None and ((need_up is not None and v >= need_up) or (need_dn is not None and v <= need_dn))]
    c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
              f"影響最大的是<b>{tv[0][0]}</b>（{f2(tv[0])}），其次 {tv[1][0]}（{f2(tv[1])}）、{tv[2][0]}（{f2(tv[2])}）。{edge_txt}" + (f"單項就會過線的有 {len(cross)} 個案例，例如：" + "、".join(cross[:3]) + "。" if cross else "沒有一個單項案例會過線。"),
              tornado(tv[:8]),
              f"每一列是模型換掉該項輸入後整本重算的加權目標價相對基準的變動；共 {len(srows)} 個案例（同一項的低、高合成一列），圖上是影響最大的 8 列。括號內依序是輸入取低值／取高值（或單一案例）的結果，不代表目標價的低與高。項目名稱沿用模型用語：k 或租金倍數＝每單位 AI 容量的年收入相對持有成本的倍數；讀法 1＝自用 AI 只計成本、不計價值。", "Sens 案例表的「相對基準」欄。")
    sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

    # ───────── 4 反向 DCF ─────────
    R = lambda lab, col="B": f"{col}{r('RevDCF', lab)}"
    ev_x = N("表4", "企業價值需放大倍數", "RevDCF", R("EV 需放大為模型的倍數"))
    im = N("表4", "現價隱含營業利益率", "RevDCF", R("現價隱含的營業利益率")); mm_ = N("表4", "模型等效營業利益率", "RevDCF", R("模型：基準的等效營業利益率"))
    ir = N("表4", "現價隱含營收倍數", "RevDCF", R("現價隱含的營收倍數"))
    iw = N("表4", "現價隱含折現率", "RevDCF", R("現價隱含的 WACC"))
    judge = S("表4", "模型對隱含營業利益率的判讀", "RevDCF", R("判讀"))
    t4 = card("t4", "表 4", "股價要成立，哪一項要變成多少？",
              f"現價隱含的企業價值是基準情境現金流折現的 <b>{fmt(ev_x, 2)} 倍</b>。三選一：{YP}2028–{YP}2032 等效營業利益率由 {pct(mm_, 1)} 升到 <b>{pct(im, 1)}</b>（模型判讀：{esc(judge)}），或這幾年營收是模型的 {fmt(ir, 2)} 倍，或折現率由 {pct(wacc, 1)} 降到 {pct(iw, 1)}。",
              table(["要成立的條件（一次只改一項）", "模型基準", "現價隱含"], [["企業價值（倍）", "1 倍", f"{fmt(ev_x, 2)} 倍"], [f"{YP}2028–{YP}2032 等效營業利益率", pct(mm_, 1), pct(im, 1)], ["2028–2032 年營收（倍）", "1 倍", f"{fmt(ir, 2)} 倍"], ["折現率", pct(wacc, 1), pct(iw, 1)]]),
              "只看現金流折現那一半、只看基準情境；年份是模型的會計年度。" + ("<b>營業利益率是評價口徑（含自用 AI 的影子效益），高於表 5 的財報口徑，兩者不能直接相比</b>" if "評價口徑" in str(k.raw("RevDCF", "A2")) else "營業利益率是財報口徑（反解時自用 AI 的影子效益不變）") + "，是 FY2028–FY2032 依現值貢獻加權的等效值。反解值不是評等門檻。", "RevDCF 各列。")
    sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

    # ───────── 5 損益 ─────────
    XE = [f"{YP}{y}" for y in YE]
    ipk = [i for i, y in enumerate(YE) if y in (2026, 2027, 2028, 2030)]
    c5 = card("c5", "圖 5", "每股盈餘往哪裡走？",
              "基準情境：" + " → ".join(f"{yl(y)} {fmt(v, 2)}" for y, v in zip(YE, e) if y in (2026, 2027, 2028, 2030) and v is not None) + f" {UN}。{yl(2028)}樂觀 {fmt(epsS['樂觀'][YE.index(2028)], 2)}、保守 {fmt(epsS['保守'][YE.index(2028)], 2)} {UN}。",
              line_chart(XE, [{"name": "樂觀", "y": epsS["樂觀"], "color": C[1], "dash": True, "label_pts": [len(YE) - 1]}, {"name": "基準", "y": e, "color": C[0], "label_pts": ipk}, {"name": "保守", "y": epsS["保守"], "color": C[2], "dash": True, "label_pts": [len(YE) - 1]}], f"{UN}／股"),
              "美國一般公認會計原則（GAAP）稀釋每股盈餘（財報口徑，不含自用 AI 的影子效益）。" + c["limits"][2] if "每股盈餘" in c["limits"][2] else "美國一般公認會計原則（GAAP）稀釋每股盈餘（財報口徑，不含自用 AI 的影子效益）。", "PL 三情境的每股盈餘列。")
    SI = r("PL", "標準損益表")
    hdr = r("PL", "項目", after=SI, exact=True)
    yc = ycols("PL", hdr, 2020, 2031)
    act = [str(k.raw("PL", f"{col}{hdr}")).rstrip().endswith("A") for col, _ in yc]
    sir = lambda nm, lab, exact=False: [N("表5", f"{nm} FY{y}", "PL", f"{col}{r('PL', lab, after=hdr, exact=exact)}") if isinstance(k.raw("PL", f"{col}{r('PL', lab, after=hdr, exact=exact)}"), float) else None for col, y in yc]
    s_rev = sir("營收", "營收", True); s_cogs = sir("營業成本", "營業成本"); s_gp = sir("毛利", "毛利", True); s_opx = sir("營業費用", "營業費用"); s_opi = sir("營業利益", "營業利益", True); s_ni = sir("稅後淨利", "稅後淨利"); s_eps = sir("每股盈餘", "EPS（GAAP")
    s_opm = [calc("表5", f"營業利益率 FY{y}", a / b, "營業利益 ÷ 營收") for (_, y), a, b in zip(yc, s_opi, s_rev)]
    na = sum(act)
    rows5 = [["營收"] + [F(v, 1) for v in s_rev]] + ([["營業成本"] + [F(v, 1) for v in s_cogs], ["毛利"] + [F(v, 1) for v in s_gp]] if any(v is not None for v in s_cogs) else []) + \
            [["營業費用" + ("" if any(v is not None for v in s_cogs) else "（含營業成本）")] + [F(v, 1) for v in s_opx], ["營業利益"] + [F(v, 1) for v in s_opi], ["　營業利益率"] + [pct(v, 1) for v in s_opm], ["稅後淨利"] + [F(v, 1) for v in s_ni], [f"每股盈餘（{UN}）"] + [F(v, 2) for v in s_eps]]
    iy = {y: i for i, (_, y) in enumerate(yc)}
    t5 = tcard("t6", "表 5", f"簡明損益表（GAAP；{na} 年實績，之後是基準情境預估）",
               f"營收 {yl(2026)} {fmt(s_rev[iy[2026]], 0)} → {yl(2028)} {fmt(s_rev[iy[2028]], 0)} {MU}；營業利益率 {yl(2026)} {pct(s_opm[iy[2026]], 1)} → {yl(2028)} {pct(s_opm[iy[2028]], 1)}。",
               table([MU] + [f"{YP}{y}" + ("" if a else " 預估") for (_, y), a in zip(yc, act)], rows5),
               "取自模型的標準損益表（情境 B）。預測年的營業成本與費用是模型由分部利益與折舊推導的拆分。" + ("" if c["fy"] else "2026 年＝前三季實績＋第四季模型。"), f"PL 標準損益表（第 {SI} 列起）。")
    sec5 = sec("s5", "5　損益") + c5 + t5

    # ───────── 6 驅動因子 ─────────
    XR = [f"{YP}{y}" for y in YR]
    series = [{"name": nm, "y": v, "color": C[i % len(C)]} for i, (nm, v) in enumerate(segs)] + ([{"name": "其他", "y": rest, "color": "#9aa0a6"}] if has_rest else [])
    g_ai = calc("圖6", f"{c['ai'][0]}營收 FY2028 ÷ FY2026 − 1", ai[i28] / ai[i26] - 1, "該列 FY2028 ÷ FY2026 − 1"); g_rev = calc("圖6", "合併營收 FY2028 ÷ FY2026 − 1", revB[i28] / revB[i26] - 1, "合併營收 FY2028 ÷ FY2026 − 1")
    c6 = card("c6", "圖 6", "營收由哪幾塊組成？AI 那一塊多大？",
              f"基準情境合併營收 {yl(2026)} {fmt(revB[i26], 0)} → {yl(2028)} {fmt(revB[i28], 0)} {MU}（兩年 {spct(g_rev, 0)}）。<b>{c['ai'][0]} {fmt(ai[i26], 1)} → {fmt(ai[i28], 1)} {MU}（{spct(g_ai, 0)}），占營收 {pct(ai_sh[i26], 0)} → {pct(ai_sh[i28], 0)}。</b>",
              bar_chart(XR, series, MU, stacked=True, split=(YR.index(2026) if not c["fy"] else YR.index(2027)) or None)
              + fold(table([MU] + XR, [[nm] + [F(v, 1) for v in vv] for nm, vv in segs] + ([["其他"] + [F(v, 1) for v in rest]] if has_rest else []) + [["合併營收"] + [F(v, 1) for v in revB]]), "展開分部營收表"),
              c["seg_note"] + seg_cut + "分隔線右邊是預估（含當年度已公布的季度）。", f"{c['seg_sheet']} 情境 B 各營收列；PL 合併營收。")
    sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6

    # ───────── 7 專屬：資本支出與現金 ─────────
    XC = [f"{YP}{y}" for y in YCF]
    c7_cal = ""
    if "現金資本支出口徑" in str(k.raw("CF", "L30")):
        j26 = YCF.index(2026)
        cash26 = N("圖7", "FY2026 實績現金資本支出（不含融資租賃）", "Q", "M36")
        f_same = calc("圖7", "FY2026 自由現金流扣股利（公司口徑資本支出）", fcf[j26] - (capex[j26] - cash26), "FY2026 自由現金流扣股利 −（公司口徑資本支出 − Q!M36）")
        c7_cal = f"注意 {yl(2026)} 兩條線口徑不同：資本支出畫的是公司口徑（含融資租賃）{fmt(capex[j26], 0)}，自由現金流卻是用現金資本支出 {fmt(cash26, 0)} 算的；用同一口徑，{yl(2026)} 的自由現金流扣股利約 {fmt(f_same, 0)}，所以 {yl(2026)} 到 {yl(2027)} 的落差有一段來自口徑切換。"
    c7 = card("c7", "圖 7", "資本支出吃掉多少營運現金？",
              f"基準情境資本支出 {yl(2026)} {fmt(capex[YCF.index(2026)], 0)} → {yl(2027)} {fmt(capex[j27c], 0)} → {yl(2028)} {fmt(capex[YCF.index(2028)], 0)} {MU}；<b>{yl(2027)}是營運現金流的 {pct(cx_ocf[j27c], 0)}</b>。扣掉股利後的自由現金流 {yl(2027)} {fmt(fcf[j27c], 0)}、{yl(2028)} {fmt(fcf[YCF.index(2028)], 0)} {MU}。" + c7_cal,
              line_chart(XC, [{"name": "營運現金流", "y": ocf, "color": C[1], "label_pts": [len(YCF) - 1]}, {"name": "資本支出", "y": capex, "color": C[3], "label_pts": [j27c, len(YCF) - 1]}, {"name": "自由現金流扣股利", "y": fcf, "color": C[0], "label_pts": [j27c, len(YCF) - 1]}], MU),
              "營運現金流、資本支出與自由現金流都是基準情境。自由現金流另扣融資租賃本金與股利；資本支出的口徑照模型（各公司口徑不同，見模型現金流頁）。", "CF 情境 B 各列。")
    jd = next((j for j in sorted(k.idx["CF"]) if j < 15 and str(k.idx["CF"][j].get("A", "")).strip().startswith("是否需要舉債")), None)
    debt_txt = ("模型對基準情境「要不要舉債或減少買回庫藏股」的判讀：" + S("圖8", "是否需要舉債或停止回購（基準）", "CF", f"C{jd}").replace("回購", "買回庫藏股") + "。") if jd else ""
    c8 = card("c8", "圖 8", "五年下來，錢夠不夠？",
              f"{gate_span} 自由現金流扣股利合計：樂觀 {fmt(gate[0], 0)}、<b>基準 {fmt(gate[1], 0)}</b>、保守 {fmt(gate[2], 0)} {MU}。" + ("基準情境為負，照本專案的收支關卡規則不列買進（目前評等不是買進，沒有影響）。" if gate[1] < 0 else "基準情境為正，收支關卡通過。") + debt_txt + ("保守情境為負。" if gate[2] < 0 <= gate[1] else ""),
              hbar_chart([(f"{s}情境", v) for s, v in zip(SC, gate)], MU, colors=[C[1], C[0], C[2]], ml=120),
              "收支關卡＝模型期間首年起五年的自由現金流扣股利合計；為負代表這五年要靠手上現金、減少買回庫藏股或舉債支應（模型的融資順序）。收支關卡是本專案定的規則，不在模型內。", "CF 收支關卡列。")
    sec7 = sec("s7", f"7　{P} 專屬：資本支出與現金", "雲端大廠的「量」是自己的 AI 容量與資本支出；本頁的歸納：關鍵在這些投資能不能賺回資金成本。") + c7 + c8

    # ───────── 8 對帳 ─────────
    rc_ = c["recon"](k)
    rows6 = []
    for nm, mv, cv in rc_:
        d = calc("表6", f"{nm} 模型 ÷ 共識 − 1", mv / cv - 1, "模型基準 ÷ 共識 − 1")
        rows6.append([nm, fmt(mv, 2 if "每股" in nm else 0), fmt(cv, 2 if "每股" in nm else 0), f"模型{'高' if d > 0 else '低'} {pct(abs(d), 0)}"])
    rows6.append(["加權目標價 對 市場共識目標價", f"{fmt(tp, 0)} {UN}", f"{fmt(tp_cons, 0)} {UN}", (X["cons"] if X else "資料日期與現價日不同") + "，粗略對照"])
    d_eps27 = rc_[1][1] / rc_[1][2] - 1; d_eps28 = rc_[3][1] / rc_[3][2] - 1
    t6 = tcard("t7", "表 6", "模型和市場共識對得起來嗎？",
               f"營收接近、獲利較低：{rows6[0][0]}{rows6[0][3]}；{rows6[1][0]}{rows6[1][3]}，{rows6[3][0]}{rows6[3][3]}。" if abs(rc_[0][1] / rc_[0][2] - 1) < 0.03 and d_eps28 < -0.03 else f"{rows6[0][0]}{rows6[0][3]}；{rows6[1][0]}{rows6[1][3]}，{rows6[3][0]}{rows6[3][3]}。",
               table(["對照項目", "本模型（基準）", "市場共識", "差距"], rows6, num_from=9), "共識的來源與日期見模型對帳頁；與現價日不同，只作對照。量（AI 容量）與資料中心層的對照在模型協調頁，Wattonomics v0.4.0 的新 GW 已出來（2026-12-16），但這個模型還沒重讀，協調頁仍是舊快照；待模型更新時對準。", "Recon 合併層對共識各列；Val 共識目標價。")
    sec8 = sec("s8", "8　對帳") + t6

    # ───────── 9 資料狀態 ─────────
    n_chk, bad = k.checks()
    t7 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
               f"模型版本 {ver}；{fmt(n_chk, 0)} 格核對值" + ("全數為 0（或 0.01 以內）。" if not bad else f"有 {len(bad)} 格不為 0（{'、'.join(f'{b[0]}!{b[1]}' for b in bad[:4])}）。") + f"模型用的股價是 {px_date} 的 {fmt(px, 2)} {UN}" + (f"；最新收盤（{px2_date}）{fmt(px2, 2)} {UN}，只換分母的上檔 {spct(up2)}（目標價未隨新股價重算；上次換價時目標價與股價同步變動）。" if px2 else "。"),
               table(["資料項", "資料日期或版本"], [["股價（模型用）", px_date]] + ([["股價（最新）", px2_date]] if px2 else []) + [["模型版本", ver]], num_from=9),
               "核對格＝模型各頁以「檢查／核對」開頭的列。", "各頁核對列；Val 現價；markets/prices/closes_latest.csv。")
    inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [edge_txt + (("單項會過線的案例：" + "、".join(cross[:4]) + "。") if cross else "敏感度表沒有單項案例會過線。"), flip_txt, f"<b>營運面</b>：{c['inval']}", "<b>每季可觀察</b>：季報的雲端營收與利益率、資本支出指引、自由現金流。"])
    pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
        f"<b>自用 AI 的價值。</b>基準假設價值中性；只計成本是 {fmt(tp_r1, 0)} {UN}（{rating(U(tp_r1))}）。這是判斷題，尚未決定。預設：維持。",
        "<b>量的對照。</b>Wattonomics v0.4.0 的新 GW 已出來（2026-12-16），但這個模型還沒重讀，協調頁仍是舊快照；待模型更新時對準。",
        ] + ([] if not px2 else [f"<b>股價日期。</b>模型用 {px_date} 的股價，最新是 {fmt(px2, 2)} {UN}（{px2_date}）。預設：下次更新時換價。"]), cls="pend")
    if X:
        assert "這是判斷題，尚未決定。預設：維持。" in pend
        pend = pend.replace("這是判斷題，尚未決定。預設：維持。", "這是判斷題，沒有公司揭露可以驗證；本專案已決定以價值中性為主值，本頁頁首並列另一種讀法。")
    limits = box("模型的已知限制", c["limits"] + ["市場共識數字的日期與現價日不同，只作對照。"])
    sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

    # ───────── 橫幅、重點觀察 ─────────
    banner = (f"<p>{P} 現價 {fmt(px, 2)} {UN}（{px_date}" + (f"；最新 {fmt(px2, 2)}" if px2 else "") + f"），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。現金流折現 {fmt(tp_dcf, 0)}、分部加總 {fmt(tp_sotp, 0)}。"
              + ("AI 容量建得快或慢都不改變評等。" if vol_same else "AI 容量的新增速度會影響評等。") + (f"只把分母換成最新收盤是 {spct(up2)}（目標價未隨新股價重算，不構成評等變更）。" if px2 and rate2 != rate else "") + f"{gate_span} 自由現金流扣股利 {fmt(gate[1], 0)} {MU}。</p>")
    if X:
        same = rating(U(tp_dcf)) == rating(U(tp_sotp))
        r1x = rating(U(tp_r1))
        edge = f"<b>在門檻上，{rate}與{r1x}都站得住，不宜單獨作為方向依據：</b>" if X.get("edge") and r1x != rate else ""
        r1b = r1_txt if not edge else f"離{r1x}線只差 {pct(-need_dn, 1)}，{r1_txt}"
        banner = (f"<p>{P} 現價 {fmt(px, 2)} {UN}（{px_date}），模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}。{edge}<b>{r1b}。</b>"
                  f"兩種估值方法{'一致' if same else '不一致'}：只看現金流折現 {fmt(tp_dcf, 0)}（{rating(U(tp_dcf))}），只看同業倍數 {fmt(tp_sotp, 0)}（{rating(U(tp_sotp))}）。{X['event']}</p>")
    assert textlen(banner) <= 200, textlen(banner)
    obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 0)} {UN}，相對現價 {spct(up)}" + (f"；只把分母換成最新收盤 {fmt(px2, 2)} {UN}是 {spct(up2)}" + (f"（照門檻是{rate2}，但目標價是用舊股價與同業報價算的，沒有隨新股價重算，所以不構成評等變更）。" if rate2 != rate else "。") if px2 else "。") + edge_txt,
           f"<b>為什麼{'看多' if up > 0.25 else '看空' if up < -0.25 else '中立'}：</b>現價{pos0}，分部加總{sotp_side}現價；兩法各半是 {spct(up)}，{rate}。只看現金流折現、基準情境，現價要成立，{YP}2028–{YP}2032 等效營業利益率要由模型的 {pct(mm_, 1)} 變成 {pct(im, 1)}，或營收是模型的 {fmt(ir, 2)} 倍。",
           f"<b>方法決定高低。</b>現金流折現 {fmt(tp_dcf, 0)}（{rating(U(tp_dcf))}）、分部加總 {fmt(tp_sotp, 0)} {UN}（{rating(U(tp_sotp))}）；自用 AI 只計成本是 {fmt(tp_r1, 0)} {UN}（{rating(U(tp_r1))}）。",
           f"<b>資本支出。</b>基準情境 {yl(2027)} {fmt(capex[j27c], 0)} {MU}，是營運現金流的 {pct(cx_ocf[j27c], 0)}；{gate_span} 自由現金流扣股利合計 {fmt(gate[1], 0)} {MU}。",
           "<b>最需要觀察：</b>資本支出占營運現金流的比率、雲端營收成長與營業利益率、自用 AI 有沒有帶來可辨認的營收（廣告、訂閱）。" + ("AI 容量新增速度換了評等不變。" if vol_same else "AI 容量新增速度會影響評等（圖 1b）。")]
    if X:
        obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 0)} {UN}，相對現價 {spct(up)}。{edge_txt}{r1_txt}。", X["why"],
               f"<b>兩種估值方法{'一致' if same else '不一致'}。</b>只看現金流折現 {fmt(tp_dcf, 0)} {UN}（{rating(U(tp_dcf))}），只看同業倍數 {fmt(tp_sotp, 0)} {UN}（{rating(U(tp_sotp))}）；模型沒有替同業倍數另做相對調整，所以只有這兩個數字。{X['own']}現金流折現把資本支出全部扣掉，同業倍數用折舊前獲利、看不到這筆支出，所以前者低、後者高。",
               f"<b>資本支出與持股。</b>{yl(2027)} 資本支出 {fmt(capex[j27c], 0)} {MU}，是營運現金流的 {pct(cx_ocf[j27c], 0)}；{gate_span} 自由現金流扣股利合計 {fmt(gate[1], 0)} {MU}。{X['ant']}",
               f"<b>最需要觀察：</b>{X['watch']}"]
    assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
    tiles = [("現價（模型用）", fmt(px, 2), UN, f"{px_date} 收盤" + (f"；最新 {fmt(px2, 2)}" if px2 else "")), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, spct(calc("橫幅", "現金流折現相對現價", U(tp_dcf), "現金流折現目標價 ÷ 現價 − 1"), 0)),
             ("分部加總", fmt(tp_sotp, 0), UN, spct(calc("橫幅", "分部加總相對現價", U(tp_sotp), "分部加總目標價 ÷ 現價 − 1"), 0)), ("自用 AI 只計成本", fmt(tp_r1, 0), UN, rating(U(tp_r1))), ("五年自由現金流扣股利", fmt(gate[1], 0), MU, f"基準情境 {gate_span}（收支關卡）")]
    navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
    sub = f"個股閱讀頁 v2.0（從底層資料重做）｜模型 {ver}｜現價日 {px_date}｜金額：美元" + ("；會計年度到 6 月底" if c["fy"] else "")
    if X: sub = sub.replace("個股閱讀頁 v2.0", "個股閱讀頁 v1.0", 1)    # fix_finish.py 會換成 fix_notes 的版本
    foot = (f"資料：{k.wb.rel}（個股模型計算程式的輸出）、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
            "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
    out = page(f"{c['title']}個股閱讀頁", sub, rate, banner, tiles, obs, navs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot)
    for a, b in (("Tokenomics IF_HoldEcon", "每 MW 年持有成本（Tokenomics 層）"), ("IF_HoldEcon", "每 MW 年持有成本"), (" IF_NonNV_Out_Trn", ""), ("IF_NonNV_Out_Trn", "Trainium 對 NVIDIA 的產出比")):
        out = out.replace(a, b)
    open(argv[2], "w").write(out)
    lib.write_ledger(argv[3])
    print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))


if __name__ == "__main__":
    build(sys.argv[1], sys.argv)
