"""實體 AI 地圖 — 判讀：由線模型成品算出「有沒有跨過門檻」「2030 年錢在哪裡」，再把數字填進導讀文字。
build_xlsx.py 呼叫 compute()（結果寫進資料活頁簿「門檻」「市場2030」「人形試算」頁）；build_html.py 呼叫 texts()（只讀活頁簿的值組句）。
線模型重校後只要重跑兩支建置程式，跨過／未跨過、年份與句子都會跟著變；本檔不寫死任何結論。
"""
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


def compute(L):
    """L＝{線代號: Line}。回傳 門檻列、市場列、人形試算列。"""
    R, S, IR, H, W, C = (L[k] for k in "123456")
    T = []

    def add(**k):
        T.append(k)
    us = {y: R.base(f"RT_PRICE_{y}") for y in YEARS}
    for key, nm in (("WAYMO", "Waymo"), ("TSLA_MY", "Tesla（Model Y）"), ("TSLA_CC", "Tesla（Cybercab）"), ("CN", "中國（百度、小馬平均）")):
        cost = {y: R.base(f"RT_CPM_{key}_{y}") for y in YEARS}
        own = {y: R.base(f"RT_OPPRICE_{key}_{y}") for y in YEARS if f"RT_OPPRICE_{key}_{y}" in R.ix}
        (lo, b, hi), src = R.get(f"RT_CPM_{key}_2030")
        oy, _ = cross(cost, own)
        if key == "CN":
            y, gap, thr, tn = oy, cross(cost, own)[1], own[2030], "當地自家車資"
        else:
            (y, gap), thr, tn = cross(cost, us), us[2030], "Robotaxi 全美平均車資"
        add(id=f"RT_{key}", line="1", name=nm, what="每付費英里全成本 2030", lo=lo, base=b, hi=hi, thr=thr, thr_name=tn, unit="美元", fmt="usd2",
            year=y, gap=gap, own_year=oy, horizon=max(YEARS), src=src)
    pbr = IR.wb["輸入"]; pr = IR.lab("輸入", "PB_TH")
    tl, tb, th = (pbr.cell(pr, c).value for c in (4, 5, 6))
    for key, nm in (("cn6ax", "中國工廠用國產六軸"), ("cncobot", "中國工廠用國產協作型"), ("for6ax", "中國工廠用外資六軸")):
        r = IR.row(f"IR.payback.{key}"); v = IR.ds[f"E{r}"].value
        add(id=f"IR_{key}", line="3", name=nm, what="每台回本期", lo=None, base=v, hi=None, thr=tb, thr_name="客戶可接受的回本期", unit="年", fmt="f1",
            year=0 if v <= tb else None, robust=(v <= tl) == (v <= th), horizon=2026, src=f"{IR.f}｜下游取數!E{r}")
    hc, hthr, prod = hum_cases(H, W)
    (_, b, _), src = H.get("HUM_PAYBACK_2026")
    s6 = H.lab("敏感度", "相對人工生產力", key_col=2); sen = H.wb["敏感度"]
    pv = sorted(sen.cell(s6, c).value for c in (5, 6))
    yy, _ = H.get("HUM_CROSS_YEAR")
    num = lambda x: int(x) if isinstance(x, (int, float)) else None
    add(id="HUM", line="4", name="全尺寸人形（取代美國工人）", what="2026 年回本期", lo=pv[0], base=b, hi=pv[1], thr=hthr, thr_name="客戶可接受的回本期", unit="年", fmt="f1",
        year=num(yy[1]), year_lo=num(yy[2]), year_hi=num(yy[0]), horizon=2035, prod26=prod[2026], prod30=prod[2030], src=src + f"；{H.f}｜敏感度!E{s6}:F{s6}")
    (mb, m, mg), _ = W.get("WH_COST_MANUAL")
    for key, pk, nm in (("AMR", "WH_AMR_PAYBACK", "搬運機器人（AMR）"), ("ASRS", "WH_ASRS_PAYBACK", "立體倉儲（AS/RS）")):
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
        return ("frag", "已跨過，最差情境沒過") if t.get("bad_ok") in (False, 0) else ("ok", "已跨過")
    return "year", f"預計 {y} 年跨過"


def pc(x, d=0):
    return f"{x * 100:.{d}f}%"


def tenth(x):
    c = "零一二三四五六七八九十"
    n = round(x * 20)
    return (c[n // 2] + "成" + ("五" if n % 2 else "")) if n >= 2 else pc(x)


def texts(T, M, HC, ln, now, extra):
    """T 門檻列（活頁簿值）、M 市場列、HC 人形試算、ln(標籤片段)→線指標、extra＝line_extra.csv。回傳 導讀三點與各線結論。"""
    t = {x["id"]: x for x in T}
    for x in T:
        x["st"], x["stx"] = status(x, now)
    ok = lambda x: x["st"] in ("ok", "frag")
    amr, asrs, hum = t["WH_AMR"], t["WH_ASRS"], t["HUM"]
    cn6, cob, for6 = t["IR_cn6ax"], t["IR_cncobot"], t["IR_for6ax"]
    way, tsl, cc = t["RT_WAYMO"], t["RT_TSLA_MY"], t["RT_TSLA_CC"]
    # 1 已跨過
    heads = (["倉儲機器人"] if ok(amr) else []) + (["中國工廠裡的國產工業機器人"] if ok(cn6) or ok(cob) else [])
    p1 = f"<b>{'現在就划算的是' + '與'.join(heads) if heads else '目前沒有一條線跨過成本門檻'}</b>："
    p1 += f"每台搬運機器人（AMR）{amr['pay']:.1f} 年回本；中國國產六軸 {cn6['base']:.1f} 年、協作型 {cob['base']:.1f} 年（客戶門檻 {cn6['thr']:g} 年），外資六軸 {for6['base']:.1f} 年{'也過了' if ok(for6) else '還沒過'}。"
    p1 += (f"但倉儲有前提：最差情境要 {amr['pay_bad']:.1f} 年回本，每行成本 {amr['hi']:.2f} 美元，比人工的 {amr['thr_bad']:.2f} 還貴。" if amr["st"] == "frag"
           else f"倉儲即使在最差情境（{amr['pay_bad']:.1f} 年回本），每行成本也低於人工。" if ok(amr) else "")

    # 2 Robotaxi 與人形
    def yr(x, nm):
        return f"{nm}{x['year']} 年{'已經' if x['year'] <= now else '才'}低於平均車資（{'只' if x['gap'] < 0.05 else ''}低 {pc(x['gap'], 1)}）" if x["year"] else f"{nm}到 {x['horizon']} 年都高於平均車資"
    own_no = [n for x, n in ((way, "Waymo"), (tsl, "Tesla Model Y"), (cc, "Cybercab")) if not x.get("own_year")]
    own_yes = [f"{n} {x['own_year']} 年" for x, n in ((way, "Waymo"), (tsl, "Tesla Model Y"), (cc, "Cybercab")) if x.get("own_year")]
    own = (f"若比各自的定價，到 {way['horizon']} 年都還沒跨過" if len(own_no) == 3 else "若比各自的定價，" + "、".join(own_yes) + " 跨過" + (f"，{'、'.join(own_no)} 沒有" if own_no else ""))
    if tsl["year"] and way["year"] and min(tsl["year"], way["year"]) > now and max(tsl["gap"], way["gap"]) < 0.05:
        rt = f"把研發與平台費用算進來，Tesla（Model Y）{tsl['year']} 年、Waymo {way['year']} 年才低於模型假設的全美平均車資，而且只低 {pc(tsl['gap'], 1)} 與 {pc(way['gap'], 1)}；{own}。"
    else:
        rt = f"把研發與平台費用算進來，{yr(tsl, 'Tesla（Model Y）')}，{yr(way, 'Waymo ')}；{own}。"
    c = {x["key"]: x for x in HC}
    low, lowwh = c["low"], c["lowwh"]
    hz = max(low["vals"])
    hy = f"基準 {hum['year']} 年達到 {hum['thr']:g} 年回本" if hum["year"] else f"基準到 {hum['horizon']} 年都達不到 {hum['thr']:g} 年回本"
    ass = f"但靠一個沒有公開實測的假設：機器人產出是工人的{tenth(hum['prod26'])}，2030 年升到{tenth(hum['prod30'])}"
    lowt = f"若一直只有{tenth(low['prod'])}，" + (f"要到 {low['year']} 年" if low["year"] else f"到 {hz} 年也過不了")
    done = [n for x, n in ((tsl, "Robotaxi"), (hum, "人形")) if ok(x)]
    head = "Robotaxi 與人形還沒跨過" if not done else "Robotaxi 與人形都已跨過" if len(done) == 2 else f"{done[0]}已跨過，{'人形' if done[0] == 'Robotaxi' else 'Robotaxi'}還沒"
    p2 = f"<b>{head}</b>：Robotaxi {rt}人形{hy}，{ass}；{lowt}。"
    # 3 錢
    comp = next(x for x in M if x["name"] == "共用零組件"); hs = ln("合計中人形")["base"]
    bn = lambda x: f"{x['base'] * 10:,.0f} 億美元"
    p3 = (f"<b>2030 年最大的一塊市場是{M[0]['name']}，約 {bn(M[0])}</b>：其次是" + "、".join(f"{x['name']}{'' if x['name'].endswith('）') else ' '}{bn(x)}" for x in M[1:4]) + "，其餘見下圖。各項有重疊，不能相加。"
          + f"零組件有 {pc(hs)} 來自人形，人形延後，這一塊就跟著延後。")
    noa26, noa, val26, val = ln("NOA 滲透率 2026"), ln("NOA 滲透率 2030"), ln("每車智能內容 2026"), ln("每車智能內容 2030")
    co26, co = ln("協作型占比 2026"), ln("協作型占比 2030")
    concl = {
        "1": rt[0:],
        "2": f"中國新車裝城市輔助駕駛（NOA）的比例，基準由 2026 年 {pc(noa26['base'])} 升到 2030 年 {pc(noa['base'])}，每車智能內容由 {val26['base']:,.0f} 升到 {val['base']:,.0f} 美元。但 NOA 車有 {pc(extra['OEM_SELF_DEV'])} 是車廠自研，錢不會全落到外部供應商。",
        "3": f"在中國工廠，國產六軸{'已' if ok(cn6) else '未'}低於客戶的 {cn6['thr']:g} 年門檻，協作型{'也已跨過' if ok(cob) and ok(cn6) else '已跨過' if ok(cob) else '還沒'}，外資六軸{'已跨過' if ok(for6) else '還沒'}。協作型占比 2026 到 2030 年只由 {pc(co26['base'], 1)} 變為 {pc(co['base'], 1)}；模型目前沒有 AI 帶動需求的證據。",
        "4": f"{hy}，{ass}。{lowt}；再改用倉儲工人的時薪，" + (f"要到 {lowwh['year']} 年" if lowwh["year"] else f"{hz} 年也過不了") + "。",
        "5": f"基準下兩種系統的每行成本都{'低於' if ok(amr) and ok(asrs) else '未全部低於'}人工，AMR {amr['pay']:.1f} 年、立體倉儲 {asrs['pay']:.1f} 年回本。" + ("最差情境（揀貨效率、設備單價與配置同時不利）反而比人工貴。" if "frag" in (amr["st"], asrs["st"]) else ""),
        "6": f"2030 年五條線合計 {bn(comp)}（{comp['lo'] * 10:,.0f}～{comp['hi'] * 10:,.0f}），其中 {pc(hs)} 來自人形；諧波減速機更高，{pc(ln('諧波需求中')['base'])}。人形出貨量是這條線最大的變數。",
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


def invest_texts(vals, name):
    """可投資性頁首三點。vals＝估值字典（已含 mflag、near）。"""
    act = {k: v for k, v in vals.items() if v["tier"] != "暫停評等"}
    sus = [k for k in vals if k not in act]
    n = lambda t: sum(v["tier"] == t for v in act.values())
    order = ("強力買進", "買進", "中立", "放空", "強力放空", "收支不足")
    buy = [k for k, v in act.items() if v["tier"] in ("強力買進", "買進")]
    dcf_only = [k for k in buy if act[k]["dcf_up"] is not None and LV[act[k]["cmp_tier"]] < 4 <= LV[act[k]["dcf_tier"]]]
    split = [k for k, v in act.items() if v["mflag"] == "兩法不一致"]
    J = lambda ks: "、".join(name[k] for k in ks)
    p1 = (f"<b>{len(act)} 家有評等，偏空的比偏多的{'多' if n('放空') + n('強力放空') > len(buy) else '少'}</b>：" + "、".join(f"{t} {n(t)}" for t in order if n(t)) + "。"
          + (f"另有 {len(sus)} 家暫停評等：{J(sus)}（模型過時，待重建），不計入家數。" if sus else ""))
    p2 = (f"<b>買進以上的 {len(buy)} 家，{len(dcf_only)} 家只有現金流折現支持</b>：{J(dcf_only)}，用同業倍數算都不到買進。" if dcf_only else f"<b>買進以上的 {len(buy)} 家，兩種方法都支持。</b>")
    p2 += f"另外，{len(split)} 家兩種方法差兩級以上；平均後即使落在「中立」，意思是不知道，不是估值合理。" if split else ""
    chk = {k: v for k, v in act.items() if v["conf"]}
    c = lambda t: sum(v["conf"] == t for v in chk.values())
    days = sorted({v["conf_date"] for v in chk.values()})
    good = [k for k in buy if act[k]["conf"] == "可以依據"]
    low = [k for k in buy if act[k]["conf"] and act[k]["conf"] != "可以依據"]
    p3 = (f"<b>評等的把握不一樣</b>：{days[-1]} 逐家檢查過 {len(chk)} 家，可以依據 {c('可以依據')}、把握低 {c('把握低')}、還不能判斷 {c('還不能判斷')}"
          + "".join(f"、{t} {c(t)}" for t in ("目標價待重建", "模型過時") if c(t)) + f"。買進以上的 {len(buy)} 家裡，"
          + (f"查過且可以依據的有 {len(good)} 家（{J(good)}）" if good else "還沒有一家查過而且可以依據") + (f"；{J(low)} 查過但把握不足" if low else "") + "，其餘還沒做這項檢查。")
    return [p1, p2, p3]
