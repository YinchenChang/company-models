"""實體 AI 地圖 — 判讀：由線模型成品算出「有沒有跨過門檻」「2030 年錢在哪裡」，再把數字填進導讀文字。
build_xlsx.py 呼叫 compute()（結果寫進資料活頁簿「門檻」「市場2030」「人形試算」頁）；build_html.py 呼叫 texts()（只讀活頁簿的值組句）。
線模型重校後只要重跑兩支建置程式，跨過／未跨過、年份與句子都會跟著變；本檔不寫死任何結論。
"""
import re

YEARS = range(2026, 2033)


class Line:
    """一條線的成品活頁簿：下游取數以代號取列；其他頁以欄 A 標籤取列。"""
    def __init__(self, path, rel, wb):
        self.f, self.wb, self.ds = rel(path), wb, wb["下游取數"]
        self.ix = {}
        for r in range(1, self.ds.max_row + 1):
            a = self.ds.cell(r, 1).value
            if a is not None:
                self.ix.setdefault(str(a).strip(), r)

    def row(self, key):
        if key not in self.ix:
            raise SystemExit(f"{self.f} 下游取數找不到 {key}")
        return self.ix[key]

    def get(self, key, cols="CDE"):
        r = self.row(key)
        return [self.ds[f"{c}{r}"].value for c in cols], f"{self.f}｜下游取數!{cols[0]}{r}" + (f":{cols[-1]}{r}" if len(cols) > 1 else "")

    def base(self, key, col="D"):
        return self.ds[f"{col}{self.row(key)}"].value

    def lab(self, sheet, label, key_col=1, start=1):
        ws = self.wb[sheet]
        for r in range(start, ws.max_row + 1):
            v = ws.cell(r, key_col).value
            if v is not None and str(v).strip() == label:
                return r
        raise SystemExit(f"{self.f} {sheet} 找不到「{label}」")


def cross(cost, price):
    """逐年比較：回傳 (第一個成本 ≤ 價格的年份或 None, 當年低幾成)。兩者都要有值才比。"""
    for y in sorted(set(cost) & set(price)):
        if cost[y] <= price[y]:
            return y, 1 - cost[y] / price[y]
    return None, None


def bom_share(H, expr):
    """segments.csv「人形 BOM 對應列」→ 占每台 BOM 比例。以 + 相加；* 後接下游取數代號＝每台用量。"""
    ws = H.wb["計算"]
    tot = ws.cell(H.lab("計算", "每台 BOM 合計"), 2).value
    s, cells = 0, []
    for part in expr.split("+"):
        lab, _, q = part.partition("*")
        r = H.lab("計算", lab.strip()); v = ws.cell(r, 2).value
        cells.append(f"B{r}")
        s += v * (H.base(q.strip()) if q else 1)
    return s / tot, f"{H.f}｜計算!{'、'.join(cells)} ÷ B{H.lab('計算', '每台 BOM 合計')}"


def hum_cases(H, W):
    """人形回本期試算：照線模型的公式，只換「相對人工生產力」路徑與時薪；先驗證基準與線模型逐年相同。"""
    inp, sc = H.wb["輸入"], H.wb["情境"]
    I = {}
    for r in range(1, inp.max_row + 1):
        if inp.cell(r, 1).value and isinstance(inp.cell(r, 9).value, (int, float)):
            I[str(inp.cell(r, 1).value).strip()] = inp.cell(r, 9).value
    st = H.lab("情境", "情境：基準")
    yr = {sc.cell(st + 1, c).value: c for c in range(2, 12)}
    g = lambda label: {int(y): sc.cell(H.lab("情境", label, start=st), c).value for y, c in yr.items()}
    price, prod, pb = g("售價"), g("相對人工生產力"), g("回本期（99＝不回本）")
    hrs = 8760 * I["util"]

    def pay(y, p, wage):
        save = hrs * (1 - I["down"]) * p * wage - (I["maint"] * price[y] + I["pkw"] * hrs * I["elec"] + I["soft"])
        return 99 if save <= 0 else price[y] * (1 + I["deploy"]) / save
    for y in price:
        if abs(pay(y, prod[y], I["wage_us"]) - pb[y]) > 1e-6 * pb[y]:
            raise SystemExit(f"人形試算與線模型 {y} 年回本期不符（線模型公式改了，judge.py 要跟著改）")
    low = inp.cell(H.lab("輸入", "prod"), 5).value
    wh = W.base("WH_W_LOADED_US")
    out = []
    for key, name, path, wage in (("base", "基準", prod, I["wage_us"]), ("hold", f"生產力停在 {prod[2026]:g}", {y: prod[2026] for y in price}, I["wage_us"]),
                             ("low", f"生產力停在 {low:g}", {y: low for y in price}, I["wage_us"]),
                             ("lowwh", f"生產力停在 {low:g}，且用倉儲工人時薪", {y: low for y in price}, wh)):
        v = {y: pay(y, path[y], wage) for y in price}
        out.append(dict(key=key, name=name, prod=path[2026], wage=wage, vals=v, year=next((y for y in sorted(v) if v[y] <= I["thr"]), None)))
    return out, I["thr"], prod


def ir_payback(IR):
    """中國工廠回本期試算：照線模型公式重算，只改「每班省的人數」或「班次」一項，另算兩項同時不利（both）；先驗證基準與線模型相同。"""
    ws = IR.wb["輸入"]
    I = {str(ws.cell(r, 1).value).strip(): [ws.cell(r, c).value for c in (4, 5, 6)] for r in range(1, ws.max_row + 1)
         if ws.cell(r, 1).value and isinstance(ws.cell(r, 5).value, (int, float))}
    b = lambda k: I[k][1]
    out = {}
    for key, body, integ, fte, kw in (("cn6ax", "BODY_6AX", "INTEG", "FTE", "KW"), ("cncobot", "BODY_COBOT", "INTEG_C", "FTE_C", "KW_C"), ("for6ax", "BODY_6AX_F", "INTEG", "FTE", "KW")):
        def pay(f, sh):
            inv = b(body) * (1 + b(integ))
            net = b("WAGE") * b("LOAD") * f * sh - b(kw) * b("HRS") * sh * b("ELEC") - inv * b("MAINT")
            return inv / net if net > 0 else 99
        base = IR.ds[f"E{IR.row(f'IR.payback.{key}')}"].value
        if abs(pay(b(fte), b("SHIFTS")) - base) > 1e-6 * base:
            raise SystemExit(f"工業機器人回本試算與線模型 {key} 不符（線模型公式改了，judge.py 要跟著改）")
        out[key] = dict(half=pay(I[fte][0], b("SHIFTS")), one=pay(b(fte), I["SHIFTS"][0]), both=pay(I[fte][0], I["SHIFTS"][0]), best=min(pay(I[fte][2], b("SHIFTS")), pay(b(fte), I["SHIFTS"][2])), sh=b("SHIFTS"), fte=b(fte), fte_lo=I[fte][0])
    return out


def manual_same_case(W, label):
    """倉儲：某項輸出的悲觀情境動了哪些輸入，就用同一組輸入算人工每行成本（情境頁寫明動了哪些代號）。"""
    sc, inp = W.wb["情境"], W.wb["輸入"]
    moved = set(re.findall(r"([A-Za-z]\w*)（", str(sc.cell(W.lab("情境", label), 2).value)))
    get = lambda k, c: inp.cell(W.lab("輸入", k), c).value
    cost = lambda low: get("W0", 5) * get("LF", 4 if "LF" in low else 5) / get("M", 4 if "M" in low else 5)
    if abs(cost(set()) - W.base("WH_COST_MANUAL")) > 1e-9:
        raise SystemExit("倉儲人工成本公式與線模型不符（judge.py 要跟著改）")
    return cost(moved)


def compute(L):
    """L＝{線代號: Line}。回傳 門檻列、市場列、人形試算列。"""
    R, S, IR, H, W, C = (L[k] for k in "123456")
    T = []

    def add(**k):
        T.append(k)
    us = {y: R.base(f"RT_PRICE_{y}") for y in YEARS}
    human = R.base("RT_PRICE_HUMAN")
    ci = R.wb["成本輸入"]; fr = R.lab("成本輸入", "W_FLEET")
    fl = {int(str(ci.cell(1, c).value)[:4]): ci.cell(fr, c).value for c in range(5, 17) if str(ci.cell(1, c).value).endswith("基準")}
    for key, nm in (("WAYMO", "Waymo"), ("TSLA_MY", "Tesla（Model Y）"), ("TSLA_CC", "Tesla（Cybercab）"), ("CN", "中國（百度、小馬平均）")):
        cost = {y: R.base(f"RT_CPM_{key}_{y}") for y in YEARS}
        own = {y: R.base(f"RT_OPPRICE_{key}_{y}") for y in YEARS if f"RT_OPPRICE_{key}_{y}" in R.ix}
        (lo, b, hi), src = R.get(f"RT_CPM_{key}_2030")
        oy, _ = cross(cost, own)
        bad = {y: R.base(f"RT_CPM_{key}_{y}", "E") for y in YEARS}
        hy, _ = cross(cost, {y: human for y in YEARS})
        # 門檻一律比自家車資；全美平均車資（模型假設，高於各家定價）只作對照（avg_*）
        cn = key == "CN"
        ay, agap = (None, None) if cn else cross(cost, us)
        add(id=f"RT_{key}", line="1", name=nm, what="每付費英里全成本 2030", lo=lo, base=b, hi=hi, thr=own[2030], thr_name="當地自家車資 2030" if cn else "自家車資 2030", unit="美元", fmt="usd2",
            year=oy, gap=cross(cost, own)[1], own_year=oy, horizon=max(YEARS), src=src,
            bad_year=cross(bad, own)[0], hum_price=None if cn else human, hum_year=None if cn else hy, hum_cost=cost[hy] if hy and not cn else None,
            cost_h=cost[max(YEARS)], own_h=own[max(YEARS)], avg_year=ay, avg_gap=agap, avg_price=None if cn else us[2030], avg_bad_year=None if cn else cross(bad, us)[0],
            avg_top=None if cn else all(us[z] > own[z] for z in own),
            fleet0=fl[min(fl)] if key == "WAYMO" else None, fleet1=fl[max(YEARS)] if key == "WAYMO" else None)
    pbr = IR.wb["輸入"]; pr = IR.lab("輸入", "PB_TH")
    tl, tb, th = (pbr.cell(pr, c).value for c in (4, 5, 6))
    pbx = ir_payback(IR)
    for key, nm in (("cn6ax", "中國工廠用國產六軸"), ("cncobot", "中國工廠用國產協作型"), ("for6ax", "中國工廠用外資六軸")):
        r = IR.row(f"IR.payback.{key}"); v = IR.ds[f"E{r}"].value
        x = pbx[key]; worst = max(x["half"], x["one"])
        add(id=f"IR_{key}", line="3", name=nm, what="每台回本期", lo=x["best"], base=v, hi=worst, thr=tb, thr_name="客戶可接受的回本期", unit="年", fmt="f1",
            year=0 if v <= tb else None, robust=(v <= tl) == (v <= th), bad_ok=x["both"] <= tb, one=x["one"], half=x["half"], both=x["both"], shifts=x["sh"], horizon=2026, src=f"{IR.f}｜下游取數!E{r}")
    hc, hthr, prod = hum_cases(H, W)
    (_, b, _), src = H.get("HUM_PAYBACK_2026")
    s6 = H.lab("敏感度", "相對人工生產力", key_col=2); sen = H.wb["敏感度"]
    pv = sorted(sen.cell(s6, c).value for c in (5, 6))
    yy, _ = H.get("HUM_CROSS_YEAR")
    num = lambda x: int(x) if isinstance(x, (int, float)) else None
    add(id="HUM", line="4", name="全尺寸人形（取代美國工人）", what="2026 年回本期", lo=pv[0], base=b, hi=pv[1], thr=hthr, thr_name="客戶可接受的回本期", unit="年", fmt="f1",
        year=num(yy[1]), year_lo=num(yy[2]), year_hi=num(yy[0]), horizon=2035, prod26=prod[2026], prod30=prod[2030], hold_year=hc[1]["year"], hold_pay=hc[1]["vals"].get(hc[1]["year"]), low_prod=hc[2]["prod"], low_year=hc[2]["year"], wh_prod=W.wb["輸入"].cell(W.lab("輸入", "th"), 5).value, src=src + f"；{H.f}｜敏感度!E{s6}:F{s6}")
    m = W.base("WH_COST_MANUAL")
    for key, pk, nm, lab in (("AMR", "WH_AMR_PAYBACK", "搬運機器人（AMR）", "AMR 貨到人每行成本（USD/行）"), ("ASRS", "WH_ASRS_PAYBACK", "立體倉儲（AS/RS）", "AS/RS 每行成本（USD/行）")):
        mb = manual_same_case(W, lab)      # 悲觀情境的機器人成本，要和同一組輸入下的人工成本比
        (bad, v, good), src = W.get(f"WH_COST_{key}"); (pbad, p, pgood), _ = W.get(pk)
        add(id=f"WH_{key}", line="5", name=nm, what="每訂單行成本", lo=good, base=v, hi=bad, thr=m, thr_name="人工揀貨成本", unit="美元", fmt="usd2",
            year=0 if v <= m else None, bad_ok=bad <= mb, thr_bad=mb, pay=p, pay_bad=pbad, horizon=2026, src=src)
    M = []

    def mk(nm, tri, src, k, note, line):
        lo, b, hi = sorted(float(x) * k for x in tri)
        M.append(dict(name=nm, lo=lo, base=float(tri[1]) * k, hi=hi, note=note, line=line, src=src))
        assert lo <= M[-1]["base"] <= hi
    r = [IR.row(f"IR.mv.global.2030.{x}") for x in ("lo", "base", "hi")]
    mk("工業機器人本體", [IR.ds[f"E{x}"].value for x in r], f"{IR.f}｜下游取數!E{r[0]}、E{r[1]}、E{r[2]}", 1, "全球，不含系統整合", "3")
    mk("共用零組件", *C.get("零組件不重複合計 2030", "BCD"), 1e-3, "不含靈巧手、運算、電池", "6")
    mk("立體倉儲（AS/RS）", *W.get("WH_ASRS_MKT_2030"), 1, "全球系統營收", "5")
    mk("行動機器人（AMR 等）", *W.get("WH_AMR_MKT_2030"), 1, "全球營收", "5")
    r = next(i for i in range(1, S.ds.max_row + 1) if S.ds.cell(i, 1).value == "中國智能內容市場" and str(S.ds.cell(i, 2).value) == "2030")
    mk("中國智慧車內容", [S.ds[f"{c}{r}"].value for c in "CDE"], f"{S.f}｜下游取數!C{r}:E{r}", 1, "感測、運算、授權與線控底盤", "2")
    mk("美國 Robotaxi 車資", *R.get("RT_GB_2030"), 1e-3, "乘客付的錢，不是利潤", "1")
    r = next(i for i in range(1, S.ds.max_row + 1) if S.ds.cell(i, 1).value == "FSD 年末年化營收" and str(S.ds.cell(i, 2).value) == "2030")
    mk("Tesla FSD 訂閱", [S.ds[f"{c}{r}"].value for c in "CDE"], f"{S.f}｜下游取數!C{r}:E{r}", 1, "年末年化；本圖智慧車線估計", "2")
    M.sort(key=lambda x: -x["base"])
    return T, M, hc


# ------------------------------------------------------------------ 文字
def status(t, now):
    """(代碼, 顯示文字)"""
    y = t.get("year")
    if y is None:
        return "no", ("還沒跨過" if t["horizon"] <= now else f"{t['horizon']} 年前沒跨過")
    if y <= now:
        ir = None if not t.get("shifts") else f"已跨過，但靠{cn_n(t['shifts'])}班制" if max(t["one"], t["half"]) > t["thr"] else "已跨過，但兩項不利就不過"
        return ("frag", ir or "已跨過，但悲觀情境沒過") if t.get("bad_ok") in (False, 0) else ("ok", "已跨過")
    return "year", f"預計 {y} 年跨過"


def cn_n(x):
    return {1: "一", 2: "兩", 3: "三", 4: "四", 5: "五", 6: "六", 7: "七", 8: "八", 9: "九"}.get(int(x), f"{x:g}")


def plain(s):
    return re.sub(r"<[^>]+>", "", s)


def pc(x, d=0):
    return f"{x * 100:.{d}f}%"


def tenth(x):
    c = "零一二三四五六七八九十"
    n = round(x * 20)
    return (c[n // 2] + "成" + ("五" if n % 2 else "")) if n >= 2 else pc(x)


def texts(T, M, HC, ln, now, extra):
    """T 門檻列（活頁簿值）、M 市場列、HC 人形試算、ln(標籤片段)→線指標、extra＝{代號: line_extra.csv 列}。回傳 導讀前三點與各線結論（第四點見 rating_lead）。"""
    t = {x["id"]: x for x in T}
    for x in T:
        x["st"], x["stx"] = status(x, now)
    ok = lambda x: x["st"] in ("ok", "frag")
    amr, asrs, hum = t["WH_AMR"], t["WH_ASRS"], t["HUM"]
    cn6, cob, for6 = t["IR_cn6ax"], t["IR_cncobot"], t["IR_for6ax"]
    way, tsl, cc, cnr = t["RT_WAYMO"], t["RT_TSLA_MY"], t["RT_TSLA_CC"], t["RT_CN"]
    hz = way["horizon"]
    # 1 已經划算的
    heads = (["美國倉儲機器人"] if ok(amr) else []) + (["中國工廠的國產工業機器人"] if ok(cn6) or ok(cob) else [])
    fr_ = [x for x in (amr, cn6) if x["st"] == "frag"]
    lohi = sorted({f"{cn6['one']:.1f}", f"{cn6['half']:.1f}"}, key=float)
    p1 = f"<b>{'已經划算的是' + '與'.join(heads) + ('，但都有前提' if len(fr_) == 2 else '') if heads else '目前沒有一條線跨過成本門檻'}</b>："
    p1 += f"國產六軸基準 {cn6['base']:.1f} 年回本（門檻 {cn6['thr']:g} 年）" + (f"，只開一班或每班只省半個人就要 {'～'.join(lohi)} 年。" if cn6["st"] == "frag" else "。")
    p1 += f"倉儲搬運機器人 {amr['pay']:.1f} 年，" + (f"悲觀情境要 {amr['pay_bad']:.1f} 年，比人工還貴。" if amr["st"] == "frag" else f"悲觀情境也低於人工成本。" if ok(amr) else "成本仍高於人工。")
    p1 += f"外資六軸{'也過了' if ok(for6) else '還沒過'}。"

    # 2 Robotaxi 與人形
    c = {x["key"]: x for x in HC}
    low, lowwh = c["low"], c["lowwh"]
    hh = max(low["vals"])
    rts = ((way, "Waymo"), (tsl, "Tesla Model Y"), (cc, "Tesla Cybercab"), (cnr, "中國業者"))
    own_no, own_yes = [n for x, n in rts if not x["own_year"]], [f"{n} {x['own_year']} 年" for x, n in rts if x["own_year"]]
    own = (f"各家到 {hz} 年都還高於自己的車資" if not own_yes else "、".join(own_yes) + "低於自己的車資" + (f"，{'、'.join(own_no)}到 {hz} 年還沒" if own_no else ""))
    allno = not way["avg_bad_year"] and not tsl["avg_bad_year"]
    top = all(x["avg_top"] for x in (way, tsl, cc))
    av = lambda x, nm, w="": f"{nm}{w}{x['avg_year']} 年" if x["avg_year"] else f"{nm}{hz} 年前都不會"
    rt_s = (f"含研發與平台費用，{own}。若改比平均車資，{av(tsl, 'Tesla（Model Y）', '約 ')}、{av(way, 'Waymo ', '約 ')}低於它，前提是車隊快速變大"
            + (f"；悲觀情境到 {hz} 年都過不了。" if allno else "。") + "平均車資是模型假設，逐年下降" + ("，而且高於各家自己的定價，兩組假設還沒對齊。" if top else "。"))
    lowt = f"只有工人的{tenth(low['prod'])}，要到 {low['year']} 年" if low["year"] else f"只有工人的{tenth(low['prod'])}，到 {hh} 年也過不了"
    hy = f"基準 {hum['year']} 年達到 {hum['thr']:g} 年回本" if hum["year"] else f"基準到 {hum['horizon']} 年都達不到 {hum['thr']:g} 年回本"
    rt_ok = any(ok(x) for x, _ in rts)
    done = [n for x, n in ((rt_ok, "Robotaxi"), (ok(hum), "人形")) if x]
    head = "Robotaxi 與人形還沒跨過" if not done else "Robotaxi 與人形都有跨過的" if len(done) == 2 else f"{done[0]}已跨過，{'人形' if done[0] == 'Robotaxi' else 'Robotaxi'}還沒"
    rt_p = f"算全成本，{own.replace('還高於自己的車資', '高於自家車資')}；若改比{'偏高的' if top else ''}假設平均車資，{av(tsl, 'Model Y ', '是 ' if tsl['avg_year'] else '')}、{av(way, 'Waymo ')}。"
    p2 = f"<b>{head}</b>：{rt_p}人形{hy.replace('年達到', '年可')}，但產出未經實測；若{lowt}。"
    # 3 錢
    comp = next(x for x in M if x["name"] == "共用零組件"); hs = ln("合計中人形")["base"]
    bn = lambda x: f"{x['base'] * 10:,.0f} 億"
    sn = lambda x: re.sub(r"（.*$", "", x["name"])
    hr = hum_rough(ln)
    unsure = hr > M[0]["base"] or any(x["hi"] > M[0]["base"] for x in M[1:])
    wide = max(M[1:], key=lambda x: x["hi"] / M[0]["hi"])      # 高值最高的一塊附上區間
    one = lambda x: f"{sn(x)}{'約' if x is M[0] else ''} {bn(x)}{'美元' if x is M[0] else ''}" + (f"（{x['lo'] * 10:,.0f}～{x['hi'] * 10:,.0f} 億）" if x is wide else "")
    wh = [x for x in M[1:4] if x["line"] == "5" or x["line"] == 5]
    rest = [one(x) for x in M[1:4] if len(wh) < 2 or x not in wh]
    if len(wh) == 2:
        rest.append("倉儲拆成兩塊（" + "、".join(f"{x['base'] * 10:,.0f}" for x in wh) + " 億）")
    p3 = (f"<b>{'2030 年哪塊最大，還分不出來' if unsure else '2030 年已估算的市場，最大的是' + sn(M[0])}</b>：已估算的{cn_n(len(M))}塊裡，{one(M[0])}，" + "，".join(rest)
          + f"。人形整機未正式估算，出貨乘全尺寸售價約 {hr * 10:,.0f} 億（偏高）。這些是營收、有重疊，還沒估利潤歸誰。")
    # 各線結論（導讀放不下的前提寫在這裡與門檻表）
    hu = [f"{n} {x['hum_year']} 年（{x['hum_cost']:.2f}）" for x, n in ((tsl, "Model Y"), (way, "Waymo")) if x["hum_year"]]
    c1 = (rt_s + f"Waymo 車隊要由 2026 年平均 {way['fleet0']:,.0f} 台增到 {hz} 年 {way['fleet1']:,.0f} 台。"
          + (f"若比人類叫車每英里 {way['hum_price']:.2f} 美元，" + "、".join(hu) + "就低於它。" if hu else ""))
    noa26, noa, val26, val = ln("NOA 滲透率 2026"), ln("NOA 滲透率 2030"), ln("每車智能內容 2026"), ln("每車智能內容 2030")
    co26, co = ln("協作型占比 2026"), ln("協作型占比 2030")
    irs = lambda x, nm: f"{nm} {x['base']:.1f} 年" + ("" if ok(x) else "，還沒過")
    ex = lambda k: float(extra[k]["值"])
    gd = str(extra["GXO_PILOT"]["日期"])
    worse = [x for x in (amr, asrs) if x["st"] == "frag"]
    concl = {
        "1": c1,
        "2": f"中國新車裝城市輔助駕駛（城市 NOA）的比例，基準由 2026 年 {pc(noa26['base'])} 升到 2030 年 {pc(noa['base'])}；全部新車平均每車智能內容由 {val26['base']:,.0f} 升到 {val['base']:,.0f} 美元。車廠自研主要吃掉算法這一塊：2026 上半年含高速路段的 NOA 車，{pc(ex('OEM_SELF_DEV'))} 用車廠自己的算法；晶片與感測仍多向外買。",
        "3": f"中國工廠的回本期：{irs(cn6, '國產六軸')}，{irs(cob, '國產協作型')}，{irs(for6, '外資六軸')}（客戶門檻 {cn6['thr']:g} 年）。"
             + (f"國產六軸的前提是每天{cn_n(cn6['shifts'])}班、每班省一個人；" if cn6["st"] == "frag" else "")
             + f"只開一班或省的人減半時，國產六軸要 {'～'.join(lohi)} 年，協作型約 {max(cob['one'], cob['half']):.1f} 年{'，仍勉強過' if max(cob['one'], cob['half']) <= cob['thr'] else '，過不了'}；兩者同時發生則六軸 {cn6['both']:.1f} 年、協作型 {cob['both']:.1f} 年{'，都過不了' if min(cn6['both'], cob['both']) > cn6['thr'] else ''}。協作型占比 2026 到 2030 年由 {pc(co26['base'], 1)} 到 {pc(co['base'], 1)}；模型目前沒有 AI 帶動需求的證據。",
        "4": f"{hy}，但靠一個沒有公開實測的假設：產出是工人的{tenth(hum['prod26'])}，2030 年升到{tenth(hum['prod30'])}。" + (f"停在{tenth(hum['prod26'])}也是 {hum['hold_year']} 年（{hum['hold_pay']:.2f} 年回本，很勉強），前提是售價逐年下降。" if hum["hold_year"] and hum["hold_year"] == hum["year"] else "") + f"若一直{lowt}；再改用倉儲工人的時薪，" + (f"要到 {lowwh['year']} 年" if lowwh["year"] else f"{hh} 年也過不了")
             + f"。現場也還早：GXO 執行長 {gd[:4]} 年 {int(gd[5:7])} 月說，{ex('GXO_PILOT'):.0f} 個人形試點尚未達到回本。倉儲線另外假設人形產出是人工的{tenth(hum['wh_prod'])}，和本線不同。",
        "5": f"美國倉庫的基準下，兩種系統的每行成本{'都低於' if ok(amr) and ok(asrs) else '未全部低於'}人工（{amr['base']:.2f}、{asrs['base']:.2f} 對 {amr['thr']:.2f} 美元），AMR {amr['pay']:.1f} 年、立體倉儲 {asrs['pay']:.1f} 年回本。"
             + (f"悲觀情境（各自最關鍵的三項假設同時不利）{'兩者都' if len(worse) == 2 else worse[0]['name']}比人工貴，回本拉長到 " + "與 ".join(f"{x['pay_bad']:.1f} 年" for x in worse) + "。" if worse else "悲觀情境也低於人工。"),
        "6": f"2030 年五條線合計 {bn(comp)}美元（{comp['lo'] * 10:,.0f}～{comp['hi'] * 10:,.0f} 億），其中 {pc(hs)} 來自人形；諧波減速機更高，{pc(ln('諧波需求中')['base'])}。人形延後，這一塊就跟著延後。",
    }
    return [p1, p2, p3], concl


# ------------------------------------------------------------------ 可投資性
LV = {"強力買進": 5, "買進": 4, "中立": 3, "放空": 2, "強力放空": 1}
CUTS = (0.50, 0.25, -0.25, -0.50)
NEAR = 0.03      # 離評等線幾個百分點內標「接近評等線」


def method_flag(v):
    """兩種方法是否一致：差兩級以上＝兩法不一致；差一級但一正一負＝方向相反。跨圖公司不判。"""
    if "算力" in v["map"]:
        return "跨圖"
    if v["dcf_up"] is None:
        return "只有一種方法"
    d = abs(LV[v["dcf_tier"]] - LV[v["cmp_tier"]])
    return "兩法不一致" if d >= 2 else "方向相反" if d == 1 and v["dcf_up"] * v["cmp_up"] < 0 else ""


def near_line(up):
    return any(abs(up - c) <= NEAR + 1e-12 for c in CUTS)


def hum_rough(ln):
    """人形整機 2030 粗算（十億美元）＝出貨 × 全尺寸售價；出貨含小型機，所以偏高。"""
    return ln("全球人形出貨 2030")["base"] * ln("全尺寸人形售價 2030")["base"] / 1e9


def buys(vals):
    """（買進以上，其中只有現金流支持的，其中查過而且可以依據的）；檢查後評等已變的不算查過。"""
    buy = [k for k, v in vals.items() if v["tier"] in ("強力買進", "買進")]
    dcf_only = [k for k in buy if vals[k]["dcf_up"] is not None and LV[vals[k]["cmp_tier"]] < 4 <= LV[vals[k]["dcf_tier"]]]
    return buy, dcf_only, [k for k in buy if vals[k]["conf"] == "可以依據" and not vals[k]["conf_moved"]]


def rating_lead(vals):
    """導讀第四點：個股評等可以信到什麼程度。"""
    buy, dcf_only, good = buys(vals)
    if not buy:
        return "<b>目前沒有買進以上的公司</b>：評等是模型輸出，逐家的把握見「可投資性」。"
    head = "個股評等只能當線索" if len(good) * 2 < len(buy) else "買進以上的評等，多數查過"
    return (f"<b>{head}</b>：買進以上 {len(buy)} 家，" + (f"查過而且可以依據的只有 {len(good)} 家" if len(good) * 2 < len(buy) and good else f"查過而且可以依據的有 {len(good)} 家" if good else "沒有一家查過而且可以依據")
            + (f"，其中 {len(dcf_only)} 家用同業倍數算都不到買進。" if dcf_only else "。"))


def invest_texts(vals, name):
    """可投資性頁首三點。vals＝估值字典（已含 mflag、near）。"""
    act = {k: v for k, v in vals.items() if v["tier"] != "暫停評等"}
    sus = [k for k in vals if k not in act]
    n = lambda t: sum(v["tier"] == t for v in act.values())
    order = ("強力買進", "買進", "中立", "放空", "強力放空", "收支不足")
    buy, dcf_only, good = buys(act)
    xs = [k for k in buy if act[k]["mflag"] == "跨圖"]
    J = lambda ks: "、".join(name[k] for k in ks)
    p1 = (f"<b>{len(act)} 家有評等，偏空的比偏多的{'多' if n('放空') + n('強力放空') > len(buy) else '少'}</b>：" + "、".join(f"{t} {n(t)}" for t in order if n(t)) + "。"
          + (f"另有 {len(sus)} 家暫停評等：{J(sus)}（模型過時，待重建），不計入家數。" if sus else ""))
    p2 = (f"<b>買進以上的 {len(buy)} 家，{len(dcf_only)} 家只有現金流折現支持</b>：{J(dcf_only)}，用同業倍數算都不到買進。" if dcf_only else f"<b>買進以上的 {len(buy)} 家，沒有一家只靠現金流折現支持。</b>")
    p2 += f"{J(xs)}是跨圖公司，本圖沒有比兩種方法。" if xs else ""
    chk = {k: v for k, v in act.items() if v["conf"]}
    c = lambda t: sum(v["conf"] == t for v in chk.values())
    days = sorted({v["conf_date"] for v in chk.values()})
    low = [k for k in buy if act[k]["conf"] and k not in good]
    mv = sum(v["conf_moved"] for v in chk.values())
    p3 = (f"<b>評等的把握不一樣</b>：{days[-1]} 逐家檢查過 {len(chk)} 家，可以依據 {c('可以依據')}、把握低 {c('把握低')}、還不能判斷 {c('還不能判斷')}"
          + "".join(f"、{t} {c(t)}" for t in ("目標價待重建", "模型過時") if c(t)) + (f"；其中 {mv} 家評等已變，待重查" if mv else "") + f"。買進以上的 {len(buy)} 家裡，"
          + (f"查過且可以依據的有 {len(good)} 家（{J(good)}）" if good else "還沒有一家查過而且可以依據") + (f"；{J(low)} 查過但把握不足" if low else "") + "，其餘還沒做這項檢查。")
    return [p1, p2, p3]
