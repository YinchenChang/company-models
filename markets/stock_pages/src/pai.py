"""實體 AI 地圖 v0.1 版個股模型（physical_ai/<資料夾>/dist）的通用閱讀頁 v2.0（2026-12-19 起）。
資料只來自該公司 dist/ 的個股模型活頁簿（計算程式輸出）與實體 AI 地圖的每週收盤檔（physical_ai/map/data/prices.csv）。
不讀任何舊 HTML、html.json、版面程式。版面同 Novanta 等 v2.0 頁：先講結論，圖 1 回答「現價相當於模型的哪一種算法」，論述併入命題段與重點觀察。
各檔專屬的文字（命題論述、為什麼看多／看空、證據、風險、最需要觀察）放在 pai_cfg.py；文字裡會隨股價變的數字用 {px}、{up} 這類代號，由本程式代入。
用法（在 company-models 根目錄）：python3 markets/stock_pages/src/pai.py <資料夾> 輸出.html 清單.json"""
import sys, re, csv, os, itertools
from swp import *
import glob as _g, importlib.util as _iu
CFG = {}
for _f in sorted(_g.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)), "pai_cfg", "*.py"))):
    _sp = _iu.spec_from_file_location("cfg_" + os.path.basename(_f)[:-3], _f); _m = _iu.module_from_spec(_sp); _sp.loader.exec_module(_m)
    CFG[os.path.basename(_f)[:-3]] = _m.C

REPO = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
SC = ["樂觀（A）", "基準（B）", "保守（C）"]


def close_of(tk):
    for r in csv.DictReader(open(os.path.join(REPO, "physical_ai/map/data/prices.csv"), encoding="utf-8")):
        if r["tk"] == tk:
            return float(r["close"]), r["date"], r["source"], r["yahoo"], r["ccy"]
    raise KeyError(tk)


def model_close(glob_):
    """AI 軟體地圖模型：現價取具名範圍 px（無則 Val 頁「現價（…）」列），日期取 px_date（無則取該列標籤內的日期）。"""
    import openpyxl, datetime
    f = sorted(_g.glob(os.path.join(REPO, glob_)))[-1]
    wb = openpyxl.load_workbook(f, data_only=True)
    def nv(nm):
        if nm not in wb.defined_names:
            return None
        sh, ref = list(wb.defined_names[nm].destinations)[0]
        return wb[sh][ref.replace("$", "")].value
    px, d = nv("px"), nv("px_date")
    ws = wb["Val"]
    row = next((r for r in ws.iter_rows(min_row=1, max_row=80) if isinstance(r[0].value, str) and r[0].value.strip().startswith("現價")), None)
    if px is None and row is not None:
        px = row[1].value
    if d is None and row is not None:
        m = re.search(r"20\d\d-\d\d-\d\d", row[0].value)
        d = m.group(0) if m else None
    if d is None and "In" in wb.sheetnames:   # In 頁 A 欄名稱 px_date 那一列的日期
        r_ = next((r for r in wb["In"].iter_rows(min_row=1, max_row=60) if r[0].value == "px_date"), None)
        d = next((c.value for c in r_[1:] if isinstance(c.value, (datetime.date, datetime.datetime))), None) if r_ else None
    d = d.strftime("%Y-%m-%d") if isinstance(d, (datetime.date, datetime.datetime)) else str(d)[:10]
    return float(px), d, None


def lab(s, sh, j, col="A"):
    v = s.idx[sh].get(j, {}).get(col)
    return v.strip() if isinstance(v, str) else ""


def blocks(s):
    """PL 頁三個情境區塊：{A|B|C: (首列, 末列, 表頭列)}。"""
    starts = []
    for j in sorted(s.idx["PL"]):
        a = lab(s, "PL", j)
        m = re.match(r"情境 ([ABC])(（[^）]*）)?(：.*)?$", a)
        if m and m.group(1) not in [x[1] for x in starts]:
            starts.append((j, m.group(1)))
    if "B" not in [x[1] for x in starts]:   # 只有基準情境的 PL 頁（部分 AI 軟體模型）：整頁當情境 B
        starts = [(min(s.idx["PL"]), "B")]
    out = {}
    last = max(s.idx["PL"])
    for k, (j, sc) in enumerate(starts):
        end = starts[k + 1][0] - 1 if k + 1 < len(starts) else last
        isy = lambda i: any(isinstance(v, str) and re.match(r"FY20\d\d", v.strip()) and len(v.strip()) <= 16 for v in s.idx["PL"].get(i, {}).values())
        hdr = next((i for i in list(range(j, j + 3)) + list(range(j - 1, j - 4, -1)) if isy(i)), None)
        if hdr is None:
            hdr = next(i for i in sorted(s.idx["PL"]) if isy(i))
        out[sc] = (j, end, hdr, sc)
    return out


def find_in(s, b, prefixes, exclude=("率", "檢查", "年增", "：")):
    j0, j1, sc = b[0], b[1], b[3]
    for p in prefixes:
        for j in range(j0, j1 + 1):
            a0 = lab(s, "PL", j)
            m = re.match(r"^情境 ([ABC])｜", a0) or re.search(r"（情境 ([ABC])）$", a0)
            if m and m.group(1) != sc:   # 別的情境的列（區塊邊界沒有標題時會混進來）
                continue
            a = re.sub(r"^情境 [ABC]｜", "", re.sub(r"（情境 [ABC]）$", "", a0))
            if (a == p or a.startswith(p)) and not any(x in a[len(p):len(p) + 3] for x in exclude):
                return j
    return None


def sens2(s, base_tp=None):
    """Sens 頁（各檔表頭不同：驅動／案例；相對基準／加權目標價相對基準）→ s.sens_rows、s.pairs（同 swp.S.sens）。"""
    cells = {c: v for (sh, c), v in s.wb.cells.items() if sh == "Sens"}
    nz = lambda v: re.sub(r"\s+", "", str(v))
    hdr = next(i for i in range(1, 60) if cells.get(f"A{i}") in ("驅動", "案例") and any(nz(cells.get(f"{c}{i}")) in ("加權目標價", "低案加權目標價") for c in "BCDEFGH"))
    cols0 = {nz(cells.get(f"{c}{hdr}")): c for c in "ABCDEFGHIJKL" if f"{c}{hdr}" in cells}
    cols = {k.replace("低案", "低案 ").replace("高案", "高案 ") if k.startswith(("低案", "高案")) else k: v for k, v in cols0.items()}
    if "低案 加權目標價" in cols and "低案 相對基準" not in cols:   # 寬表沒有相對基準欄：以模型加權目標價算
        assert base_tp
        kc = cols["鍵"]; rows = []
        for i in range(hdr + 1, 600):
            a, key = cells.get(f"A{i}"), cells.get(f"{kc}{i}")
            if not isinstance(a, str) or key is None or str(key) in ("—", "-", "一致") or a.strip() == "基準":
                continue
            for side, tcn in (("低", "低案 加權目標價"), ("高", "高案 加權目標價")):
                d = cells.get(f"{cols[tcn]}{i}")
                if isinstance(d, float):
                    tp = s.N("圖1", f"敏感度：{a[:44]}（{side}案）", "Sens", f"{cols[tcn]}{i}")
                    rel = s.calc("圖3", f"敏感度相對基準：{a[:44]}（{side}案）", tp / base_tp - 1, "Sens 該案加權目標價 ÷ 模型加權目標價 − 1")
                    rows.append(dict(r=(i, side), key=str(key), side=side, label=f"{a.strip()}（{side}）", name=a.strip(), tp=tp, rel=rel, val=is_val(key)))
        s.sens_rows = rows
        pairs = {}
        for x in rows:
            p = pairs.setdefault(x["key"], {"name": x["name"], "lo": None, "hi": None, "val": x["val"]})
            p[{"低": "lo", "高": "hi"}[x["side"]]] = x["rel"]
        s.pairs = sorted(pairs.items(), key=lambda t: -max(abs(t[1]["lo"] or 0), abs(t[1]["hi"] or 0)))
        return rows
    if "低案 加權目標價" in cols:   # 寬表：一列一個輸入，低案、高案分兩欄
        kc = cols["鍵"]; rows = []
        for i in range(hdr + 1, 600):
            a, key = cells.get(f"A{i}"), cells.get(f"{kc}{i}")
            if not isinstance(a, str) or key is None or str(key) in ("—", "-", "一致") or a.strip() == "基準":
                continue
            for side, tcn, rcn in (("低", "低案 加權目標價", "低案 相對基準"), ("高", "高案 加權目標價", "高案 相對基準")):
                d, e = cells.get(f"{cols[tcn]}{i}"), cells.get(f"{cols[rcn]}{i}")
                if isinstance(d, float) and isinstance(e, float):
                    tp = s.N("圖1", f"敏感度：{a[:44]}（{side}案）", "Sens", f"{cols[tcn]}{i}")
                    rel = s.N("圖3", f"敏感度相對基準：{a[:44]}（{side}案）", "Sens", f"{cols[rcn]}{i}")
                    rows.append(dict(r=(i, side), key=str(key), side=side, label=f"{a.strip()}（{side}）", name=a.strip(), tp=tp, rel=rel, val=is_val(key)))
        s.sens_rows = rows
        pairs = {}
        for x in rows:
            p = pairs.setdefault(x["key"], {"name": x["name"], "lo": None, "hi": None, "val": x["val"]})
            p[{"低": "lo", "高": "hi"}[x["side"]]] = x["rel"]
        s.pairs = sorted(pairs.items(), key=lambda t: -max(abs(t[1]["lo"] or 0), abs(t[1]["hi"] or 0)))
        return rows
    kc, tc = cols["鍵"], cols["加權目標價"]
    rc = cols.get("相對基準") or cols.get("加權目標價相對基準")
    rows = []
    for i in range(hdr + 1, 600):
        a, d, e = cells.get(f"A{i}"), cells.get(f"{tc}{i}"), cells.get(f"{rc}{i}")
        if not isinstance(a, str) or not isinstance(d, float) or not isinstance(e, float):
            continue
        key = cells.get(f"{kc}{i}")
        if key is None or str(key) in ("一致", "—", "-") or a.strip() == "基準":
            continue
        m = re.search(r"[：（](敏感度)?(低|高)）?$", a.strip())
        side = m.group(2) if m else "組合"
        nm = re.sub(r"[：（](敏感度)?(低|高)）?$", "", a.strip()) if m else a.strip()
        tp = s.N("圖1", f"敏感度：{a[:50]}", "Sens", f"{tc}{i}")
        rel = s.N("圖3", f"敏感度相對基準：{a[:50]}", "Sens", f"{rc}{i}")
        rows.append(dict(r=i, key=str(key), side=side, label=a.strip(), name=nm, tp=tp, rel=rel, val=is_val(key)))
    s.sens_rows = rows
    pairs = {}
    for x in rows:
        if x["side"] == "組合":
            continue
        p = pairs.setdefault(x["key"], {"name": x["name"], "lo": None, "hi": None, "val": x["val"]})
        k = {"低": "lo", "高": "hi"}[x["side"]]
        if p[k] is None:
            p[k] = x["rel"]
    s.pairs = sorted(pairs.items(), key=lambda t: -max(abs(t[1]["lo"] or 0), abs(t[1]["hi"] or 0)))
    return rows


def make(key, out_html, out_json):
    c = {**{k: "（待寫）" for k in ("lede", "thesis", "core", "why", "evid", "risk", "watch", "rate_note")}, **CFG[key]} if os.environ.get("PAI_STUB") else CFG[key]
    P = c["name"]
    DIR = c.get("dir", "physical_ai")
    glob_ = f"{DIR}/{key}/dist/*個股模型_v*.xlsx"
    if DIR == "physical_ai":
        px2, px2d, px2src, yh, ccy = close_of(c["tk"])
        src_ = f"Yahoo Finance 日線 {yh}（physical_ai/map/data/prices.csv，地圖每週換價；{px2src.split('；')[-1].rstrip('）')}）"
    else:   # AI 軟體地圖：每週換價直接寫進模型的現價格（swai-weekly-px），最新收盤＝模型現價
        px2, px2d, ccy = model_close(glob_)
        src_ = "Yahoo Finance 收盤（AI 軟體地圖每週換價寫入模型 In 頁現價）"
    s = S(P, glob_, c["un"], c["mu"], px2, px2d, src_)
    N, Sx, A, raw, calc, find = s.N, s.Sx, s.A, s.raw, s.calc, s.find
    UN, MU = s.un, s.mu
    U = lambda v: None if v is None else v / s.px2 - 1
    sp = lambda v, d=1: "—" if v is None else ("約 0%" if abs(v) < 0.005 and d == 0 else spct(v, d))
    px_real = s.px2
    d0 = 0 if s.px2 >= 1000 else 1 if s.px2 >= 100 else 2   # 價格顯示位數
    F = lambda v: "—" if v is None else fmt(v, d0)
    notp = c.get("notp", ccy == "TWD")

    # ── Val 頁（依標籤找列；各檔版面不同：值可能在 B 或 C 欄，情境值在 B–D 或 C–E 欄）──
    vj = sorted(s.idx["Val"])
    def vrow(pats, kind="n", after=0):
        for p_, j in [(p_, j) for p_ in pats for j in vj]:   # 依樣式順序優先（同一樣式內取最上面一列）
            if j <= after:
                continue
            a = lab(s, "Val", j)
            if a and re.match(p_, a):
                for cc in "BC":
                    v = raw("Val", f"{cc}{j}")
                    if kind == "n" and isinstance(v, float):
                        return j, cc
                    if kind == "s" and isinstance(v, str) and (v.strip() in ("強力買進", "買進", "中立", "放空", "強力放空", "收支不足") or v.strip().startswith(("通過", "不通過"))):
                        return j, cc
        return None, None
    def vn(fig, nm, pats):
        j, cc = vrow(pats)
        return (N(fig, nm, "Val", f"{cc}{j}"), j) if j else (None, None)
    def vs(fig, nm, pats):
        j, cc = vrow(pats, "s")
        return Sx(fig, nm, "Val", f"{cc}{j}") if j else "—"
    def scen_cols(j):
        for i in range(j, 0, -1):
            d = s.idx["Val"].get(i, {})
            cols = [cc for cc in "BCDEF" if isinstance(d.get(cc), str) and re.match(r"情境 ?A(?![／/] ?B)", d[cc].strip()) and isinstance(d.get(chr(ord(cc) + 1)), str) and re.match(r"情境 ?B", d[chr(ord(cc) + 1)].strip())]
            if cols:
                cc = cols[0]; return cc + chr(ord(cc) + 1) + chr(ord(cc) + 2)
        return "BCD"
    def vscen(fig, nm, pats):
        for j in vj:
            a = lab(s, "Val", j)
            if a and any(re.match(p_, a) for p_ in pats):
                cs = scen_cols(j)
                if all(isinstance(raw("Val", f"{cc}{j}"), float) for cc in cs):
                    return s.row(fig, nm, "Val", j, cs, SC), j
        return None, None
    tp, r_tp = vn("橫幅", "加權目標價", [r"^目標價（DCF 與", r"^加權目標價"])
    tp_raw = tp
    tp_dcf, _ = vn("估值", "現金流折現目標價（情境加權）", [r"^DCF 目標價（情境加權", r"^DCF 目標價"])
    tp_cmp, r_cmp = vn("估值", "同業比較目標價（情境加權）", [r"^Comparable 目標價（相對倍數調整後", r"^Comparable 目標價（情境加權", r"^Comparable 目標價（EV", r"^Comparable 目標價（", r"^分部加總目標價"])
    cmp_lab = lab(s, "Val", r_cmp) if r_cmp else ""
    CMPN = "分部加總（倍數為假設）" if cmp_lab.startswith("分部加總") else "同業比較"
    import openpyxl as _ox
    _wb = _ox.load_workbook(s.wb.path, read_only=False, data_only=True)
    def named(nm):
        sh, ref = list(_wb.defined_names[nm].destinations)[0]
        return sh, ref.replace("$", "")
    if "px" in _wb.defined_names:
        psh, pref = named("px")
    else:   # 沒有具名範圍 px：取 Val 頁「現價…」列
        psh, pref = "Val", "B" + str(next(j for j in vj if lab(s, "Val", j).startswith("現價")))
    px = N("橫幅", "模型現價", psh, pref)
    try:
        dsh, dref = named("px_date")
        pxd = str(_wb[dsh][dref].value)[:10]
    except Exception:
        pxd = s.px2_date if DIR != "physical_ai" else "模型日"
    rate_m = vs("橫幅", "模型估值評等", [r"^估值評等"])
    rec_m = vs("橫幅", "模型投資建議", [r"^投資建議"])
    gate = vs("對帳", "入不敷出判定", [r"^入不敷出判定", r"^收支關卡判定"])
    if gate == "—":   # 模型沒有判定文字、只有合計數：依合計正負判讀
        gv, _ = vn("對帳", "入不敷出判定用合計（情境 B）", [r"^入不敷出判定用"])
        if gv is not None:
            gate = "通過（情境 B 合計為正）" if gv >= 0 else "不通過（情境 B 合計為負）"
    tpS, r_sc = vscen("表2", "情境目標價", [r"^各情境目標價", r"^情境目標價", r"^情境加權前", r"^各情境分部加總每股價值", r"^各情境加權目標價", r"^情境加權目標價"])
    dcfS, _ = vscen("表2", "現金流折現（12 個月後）", [r"^DCF 情境價值", r"^DCF 情境目標價", r"^分部價值：實體 AI", r"^DCF 目標價（推到目標時點"])
    cmpS, _ = vscen("表2", "同業比較（未調整）", [r"^Comparable（未調整", r"^Comparable 未調整（", r"^分部加總每股價值", r"^Comparable 情境目標價", r"^Comparable 目標價（股權價值", r"^每股價值.*Comparable 主腿"])
    if tpS is None and dcfS and cmpS:
        wv, _ = vn("表2", "DCF 權重", [r"^DCF 權重"])
        if wv is not None:
            tpS = [calc("表2", f"情境目標價 {SC[i]}", wv * dcfS[i] + (1 - wv) * cmpS[i], "DCF 權重 × DCF ＋（1 − 權重）× 分部加總") for i in range(3)]
    up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
    rate = rating(up)
    if rate_m in ("強力買進", "買進", "中立", "放空", "強力放空"):
        assert rate_m == rating(tp / px - 1), (rate_m, tp / px - 1)
    mv = calc("命題", "模型現價日以來股價變動", s.px2 / px - 1, "最新收盤 ÷ 模型現價 − 1")
    if tpS is None:   # 直式：「情境 A 目標價」「情境 B 目標價」「情境 C 目標價」三列
        js = [next((j for j in vj if lab(s, "Val", j).startswith(f"情境 {x} 目標價") and isinstance(raw("Val", f"B{j}"), float)), None) for x in "ABC"]
        if all(js):
            tpS = [N("表2", f"情境目標價 {SC[i]}", "Val", f"B{j}") for i, j in enumerate(js)]
            r_sc = None
    assert tpS, "找不到情境目標價"
    if notp:   # 台股：對外不公開目標價（physical_ai 工作單第二批起第 25 條）；價格一律換成指數（最新收盤＝100）
        kx = 100.0 / s.px2
        Z = lambda nm, v: None if v is None else calc("指數", f"{nm}（指數，最新收盤＝100）", v * kx, f"{nm} × 100 ÷ 最新收盤")
        tp, tp_dcf, tp_cmp, px = Z("加權目標價", tp), Z("現金流折現目標價", tp_dcf), Z("同業比較目標價", tp_cmp), Z("模型現價", px)
        tpS = [Z(f"情境目標價{i}", v) for i, v in enumerate(tpS)]
        dcfS = dcfS and [Z(f"現金流折現{i}", v) for i, v in enumerate(dcfS)]
        cmpS = cmpS and [Z(f"同業比較{i}", v) for i, v in enumerate(cmpS)]
        s.px2 = 100.0; s.un = UN = "指數（最新收盤＝100）"; d0 = 0
        F = lambda v: "—" if v is None else fmt(v, 0)
    rj = lambda pre: next((f"A{j}" for j in sorted(s.idx["README"]) if lab(s, "README", j).startswith(pre)), None)
    thesis_model = Sx("命題", "模型命題（模型原文）", "README", rj("命題")) if rj("命題") else ""
    inval_model = Sx("資料狀態", "模型失效條件（模型原文）", "README", rj("失效條件")) if rj("失效條件") else ""

    # ── PL 頁 ──
    B = blocks(s)
    hdr = hdr_pl = B["B"][2]
    ycols = [(cc, str(v)) for cc, v in sorted(s.idx["PL"][hdr].items(), key=lambda t: (len(t[0]), t[0])) if isinstance(v, str) and re.match(r"FY20\d\d", v.strip()) and len(v.strip()) <= 16]
    ycols = [(cc, re.sub(r"E$", "", y.strip())) for cc, y in ycols if int(re.match(r"FY(20\d\d)", y.strip()).group(1)) <= 2032]
    COLS = [cc for cc, _ in ycols]; Y = [y for _, y in ycols]
    iy = {y: i for i, y in enumerate(Y)}
    SCS = [sc for sc in "ABC" if sc in B]
    j_rev = {sc: find_in(s, B[sc], ["營收（合併）", "合併營收", "營收合計", "營收"]) for sc in SCS}
    j_oi = find_in(s, B["B"], ["營業利益（", "營業利益", "合併營業利益"])
    j_np = find_in(s, B["B"], ["稅後淨利（歸屬母公司）", "歸屬母公司淨利", "稅後淨利（歸屬", "稅後淨利"])
    j_eps = find_in(s, B["B"], ["EPS（持續營業", "EPS（調整後", "EPS（基本", "EPS", "每股盈餘"])
    j_gm = find_in(s, B["B"], ["毛利率"], exclude=())
    j_om = find_in(s, B["B"], ["營業利益率"], exclude=())
    j_ebitda = find_in(s, B["B"], ["EBITDA（", "EBITDA", "調整後 EBITDA"])
    def safe_row(fig, nm, j):
        out = []
        for cc, y in zip(COLS, Y):
            v = raw("PL", f"{cc}{j}")
            out.append(N(fig, f"{nm} {y}", "PL", f"{cc}{j}") if isinstance(v, float) else None)
        return out
    revS = {sc: [v if v is not None else 0.0 for v in safe_row("圖7", f"營收 情境 {sc}", j_rev[sc])] for sc in SCS}
    rev = revS["B"]
    oi = safe_row("表5", "營業利益", j_oi) if j_oi else None
    npb = safe_row("表5", "稅後淨利", j_np) if j_np else None
    eps = safe_row("表5", "EPS", j_eps) if j_eps else None
    gm = safe_row("表5", "毛利率", j_gm) if j_gm else None
    om = safe_row("表5", "營業利益率", j_om) if j_om else None

    # 營收分部：情境 B 區塊、合併營收列之前的「…營收」列，取加總等於合併營收的組合
    j0 = B["B"][0]
    y_chk = next((y for y in ("FY2027", "FY2028", "FY2026") if y in iy), Y[-1])
    cc_chk = COLS[iy[y_chk]]
    cand = []
    for j in range(j0, j_rev["B"]):
        a = re.sub(r"（情境 [ABC]）$", "", lab(s, "PL", j))
        if not a or any(x in a for x in ("年增", "檢查", "尾端", "參考", "份額", "比例", "占比", "售價", "銷量", "出貨", "每台", "毛利", "係數", "指數", "命題模組")):
            continue
        if "營收" not in a and not a.startswith("用途："):
            continue
        v = raw("PL", f"{cc_chk}{j}")
        if isinstance(v, float):
            cand.append((j, a, v))
    tot = raw("PL", f"{cc_chk}{j_rev['B']}")
    segs = None
    for k in range(len(cand), 0, -1):
        for comb in itertools.combinations(cand, k):
            if abs(sum(x[2] for x in comb) - tot) <= max(abs(tot) * 0.003, 1e-6) and (k > 1):
                segs = comb
                break
        if segs:
            break
        if len(cand) > 14:
            break
    if segs and any(x[1].startswith("用途：") for x in segs) and not all(x[1].startswith("用途：") for x in segs):
        segs = [x for x in segs if x[1].startswith("用途：")] or segs

    # ── 敏感度 ──
    sens2(s, tp_raw)
    if notp:
        for x in s.sens_rows:
            x["tp"] = calc("指數", f"敏感度 {x['label'][:40]}（指數）", x["tp"] * kx, "Sens 加權目標價 × 100 ÷ 最新收盤")
    rows_ = s.sens_rows
    best = max(rows_, key=lambda x: x["tp"]); worst = min(rows_, key=lambda x: x["tp"])
    opk = [x for x in s.pairs if not x[1]["val"]][:4]
    vpk = [x for x in s.pairs if x[1]["val"]][:2]
    picks = []
    for k_, v_ in opk + vpk:
        cands = [x for x in rows_ if x["key"] == k_ and x["side"] in ("低", "高")]
        if not cands:
            continue
        x = max(cands, key=lambda x: abs(x["rel"]))
        picks.append((short(x["name"], 22) + {"低": "（輸入調低）", "高": "（輸入調高）"}[x["side"]], x["r"]))
    cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
    to_mid = [x for x in rows_ if rating(U(x["tp"])) == "中立"]
    ttl = {"強力買進": "把關鍵假設換掉，強力買進撐得住嗎？", "買進": "把關鍵假設換掉，買進撐得住嗎？", "中立": "把關鍵假設換掉，評等會離開中立嗎？",
           "放空": "把關鍵假設換掉，放空撐得住嗎？", "強力放空": "把關鍵假設換掉，強力放空撐得住嗎？"}[rate]
    n_same = sum(1 for x in rows_ if rating(U(x["tp"])) == rate)
    c1 = card("c1", "圖 1b", ttl,
              f"<b>模型一共試了 {len(rows_)} 個換法，{n_same} 個維持{rate}。</b>目標價最高的換法是「{esc(short(best['name'], 22))}」{F(best['tp'])} {UN}（{rating(U(best['tp']))}），最低的是「{esc(short(worst['name'], 22))}」{F(worst['tp'])}（{rating(U(worst['tp']))}）；改變評等的有 {len(flips)} 個（往上 {up_fl} 個）。",
              ch1, f"每一列是模型改一項輸入後整本重算的加權目標價；長條顏色＝用最新收盤 {F(s.px2)} {UN}（{px2d}）照評等規則算的評等。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。本公司不讀算力層，沒有「量換低」的讀法。",
              "Val；Sens 頁各案。")

    # 圖 1：現價對各算法
    M2 = "分部加總（本模型沒有單獨的現金流折現與同業比較）" if (tp_dcf is None and tp_cmp is None) else f"現金流折現 {F(tp_dcf)}、{CMPN} {F(tp_cmp)}、兩法"
    ways = [("現金流折現（情境加權）", tp_dcf), (f"{CMPN}（情境加權）", tp_cmp), ("模型目標價（兩法加權）", tp)] + [(f"只看{SC[i]}情境", tpS[i]) for i in (0, 2)] + [("所有換法裡最高", best["tp"]), ("所有換法裡最低", worst["tp"])]
    ways = [w for w in ways if w[1] is not None]
    hi_w = max(ways, key=lambda t: t[1])
    above = [nm for nm, v in ways if v >= s.px2]
    if rate in ("強力買進", "買進"):
        t0 = f"<b>{'連保守情境都高於現價' if tpS[2] >= s.px2 else '保守情境低於現價，基準情境以上都高於現價' if tpS[1] >= s.px2 else '只有樂觀情境高於現價'}。</b>{M2}加權 {F(tp)} {UN}，對最新收盤 {F(s.px2)}。"
        q0 = f"現價相當於模型的哪一種算法？{P}的上檔靠什麼？"
    elif rate == "中立" and not above:   # 加權目標價仍在 −25% 以內，但所有算法都低於最新收盤
        t0 = (f"<b>沒有任何一種算法到得了現價，加權目標價仍在中立區間。</b>最高的是「{hi_w[0]}」{F(hi_w[1])} {UN}，最新收盤 {F(s.px2)}；{M2.rstrip('、兩法')}。")
        q0 = f"現價相當於模型的哪一種算法？"
    elif rate == "中立":
        t0 = f"<b>現價落在模型的算法之間。</b>{M2}加權 {F(tp)} {UN}，對最新收盤 {F(s.px2)}；高於現價的有 {len(above)} 種。"
        q0 = f"現價相當於模型的哪一種算法？"
    else:
        t0 = (f"<b>{'沒有任何一種算法到得了現價' if not above else '只有「' + '、'.join(above) + '」到得了現價'}。</b>最高的是「{hi_w[0]}」{F(hi_w[1])} {UN}，最新收盤 {F(s.px2)}；{M2.rstrip('、兩法')}。")
        q0 = f"用哪一種算法，{P}才值現在的股價？"
    c0 = card("c0", "圖 1｜本頁最重要的一張", q0, t0,
              hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"最新收盤 {F(s.px2)}"), ml=250),
              "每一列是模型在那個算法、情境或換法下的 12 個月目標價；長條顏色＝用最新收盤算的評等。" + (f"{CMPN}的口徑：{esc(short(cmp_lab, 60))}。" if cmp_lab else "本模型以分部加總估值，沒有單獨的同業比較。" if tp_cmp is None else ""), "Val；Sens 頁各案。")

    i27 = iy.get("FY2027")
    pe27 = calc("命題", "最新收盤 ÷ FY2027 每股盈餘（基準）", px_real / eps[i27], "最新收盤 ÷ PL 該列 FY2027") if (not c.get("no_pe")) and eps and i27 is not None and eps[i27] and eps[i27] > 0 else None
    # ── 文字代號 ──
    V = dict(px=F(s.px2), px_date=px2d, tp=F(tp), up=spct(up), rate=rate, dcf=F(tp_dcf), cmp=F(tp_cmp), tpA=F(tpS[0]), tpB=F(tpS[1]), tpC=F(tpS[2]),
             mpx=F(px), mpx_date=pxd, mv=spct(mv, 0), un=UN, mu=MU, upA=sp(U(tpS[0]), 0), upC=sp(U(tpS[2]), 0), up_dcf=sp(U(tp_dcf), 0), up_cmp=sp(U(tp_cmp), 0), pe27=fmt(pe27, 1) if pe27 else "—", nsens=str(len(s.sens_rows)), nfl=str(sum(1 for x in s.sens_rows if rating(U(x["tp"])) != rate)))
    # 文字欄也可以是函式 f(K)：需要依最新收盤判斷評等或讀敏感度列時用（K.sx(標籤) 取 Sens 一列；K.F／K.U／K.rating 同本頁）
    K = type("K", (), dict(s=s, V=V, F=staticmethod(F), U=staticmethod(U), rating=staticmethod(rating), rate=rate, tp=tp, px2=s.px2,
                            sx=staticmethod(lambda lab_: next(x for x in s.sens_rows if x["label"] == lab_))))
    T = lambda t: t(K) if callable(t) else t.format(**V)

    sec1 = sec("s1", "1　命題與核心問題",
               f"<b>模型命題（模型原文）：</b>{esc(thesis_model.replace('命題：', '').rstrip('。'))}。{c.get('model_note', '')}<br><b>我們怎麼看：</b>{T(c['thesis'])}<br><b>核心問題：</b>{T(c['core'])}" + (f" {c['fy']}" if c.get("fy") else " 會計年度＝日曆年。")) + c0 + c1

    # ── 2 估值 ──
    c2 = card("c2", "圖 2", "三個目標價對最新收盤，各在哪裡？",
              (f"<b>本模型採分部加總</b>，沒有單獨的現金流折現與同業比較；加權目標價 {F(tp)} {UN}（{spct(up)}，{rate}）。" if (tp_dcf is None and tp_cmp is None) else f"<b>現金流折現 {F(tp_dcf)}（{sp(U(tp_dcf), 0)}）、同業比較 {F(tp_cmp)}（{sp(U(tp_cmp), 0)}）</b>，兩法加權 {F(tp)} {UN}（{spct(up)}，{rate}）。"),
              hbar_chart([w for w in [("現金流折現", tp_dcf), (CMPN, tp_cmp), ("兩法加權（主要目標價）", tp)] if w[1] is not None], UN, colors=[C[0], C[1], RCOL[rate]], ref=(s.px2, f"最新收盤 {F(s.px2)}"), ml=230),
              "目標價是 12 個月後的價值，三個情境以 25%／50%／25% 加權。" + (f"{CMPN}：{esc(short(cmp_lab, 80))}。" if cmp_lab else "本模型以分部加總估值，沒有單獨的同業比較。" if tp_cmp is None else ""), f"Val!B{r_tp} 起。")
    t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
               f"樂觀 {F(tpS[0])}、基準 {F(tpS[1])}、保守 {F(tpS[2])} {UN}；相對最新收盤 {sp(U(tpS[0]), 0)}／{sp(U(tpS[1]), 0)}／{sp(U(tpS[2]), 0)}。",
               table(["項目"] + SC, ([["現金流折現（12 個月後）"] + [F(v) for v in dcfS]] if dcfS else []) + ([[f"{CMPN}（未調整）"] + [F(v) for v in cmpS]] if cmpS else []) + [["情境目標價"] + [F(v) for v in tpS], ["相對最新收盤"] + [sp(U(v), 0) for v in tpS]]),
               "情境權重 25%／50%／25%；同業比較若有相對倍數調整，以進加權的值為準（見模型 Val 頁）。", (f"Val!B{r_sc}:D{r_sc} 等。" if r_sc else "Val 頁各情境現金流折現、同業比較與 DCF 權重列（情境目標價由兩法依權重加權算出）。"))
    sec2 = sec("s2", "2　估值") + c2 + t2
    c3, c4, op, vp = tornado_cards(s)
    sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動（一次只改一項、整本重算）。") + c3 + c4

    # ── 4 反向 DCF（Recon 反解表；三種版式：鍵／反解值／基準值、解／基準值、一列一個驅動）──
    rr, jr, hdr = [], None, {}
    for j in sorted(s.idx["Recon"]):
        if lab(s, "Recon", j) in ("反解目標", "驅動", "主導變數"):
            jr = j
            hdr = {cc: str(v).strip() for cc, v in s.idx["Recon"][j].items() if cc != "A" and isinstance(v, str)}
            break
    def hcol(*names):
        return next((cc for cc, h in hdr.items() if any(h.startswith(n) for n in names)), None)
    c_sol, c_base, c_note = hcol("反解值", "解", "目標價＝現價", "支持現價所需值"), hcol("基準值", "基準"), hcol("說明")
    c_up, c_dn = hcol("升一級"), hcol("降一級")
    rnames = {str(d.get("A")).strip(): str(d.get("B")).strip() for d in s.idx.get("In", {}).values() if isinstance(d.get("A"), str) and isinstance(d.get("B"), str) and re.match(r"^[A-Za-z_][A-Za-z0-9_]*$", d["A"].strip())}
    rnames.update(c.get("recon_names", {}))
    def fz(v, base, item, nt=""):
        if isinstance(v, str):
            return v if "無解" not in v else "找不到解"
        if v is None:
            return "—"
        if v == -1 and re.search(r"[−-]1＝|無解", str(nt or "")):
            return "找不到解"
        if re.search(r"β|彈性|P/E|EV/|EV／|倍數|本益比", item) and not ("倍" in item and base == 1):
            return fmt(v, 2 if abs(v) < 100 else 0)
        if "倍" in item and not isinstance(base, str) and base == 1:
            return fmt(v, 1 if abs(v) < 100 else 0) + " 倍"
        if isinstance(base, float) and abs(base) < 1.5 and base != 1 and abs(v) < 20:
            return pct(v, 1)
        return pct(v, 1) if abs(v) < 1.5 and not (isinstance(base, float) and abs(base) >= 1.5) else fmt(v, 2 if abs(v) < 100 else 0)
    if jr and c_sol:
        for j in range(jr + 1, jr + 25):
            a = lab(s, "Recon", j)
            if not a:
                if rr:
                    break
                continue
            if a.startswith(("對照", "項目")):
                break
            def rv(cc, nm):
                if cc is None:
                    return None
                v = raw("Recon", f"{cc}{j}")
                return None if v is None else N("表4", nm, "Recon", f"{cc}{j}") if isinstance(v, float) else Sx("表4", nm, "Recon", f"{cc}{j}")
            base = rv(c_base, f"基準值：{a}")
            nt = rv(c_note, f"說明：{a}")
            if hdr.get(c_sol, "").startswith("反解值"):            # 版式一：A＝反解目標，說明＝要改的那一項
                tgt, item = a, short(str(nt or ""), 40)
                outs = [(tgt, rv(c_sol, f"反解值：{a}"))]
            elif c_up or c_dn:                                     # 版式三：A＝驅動
                tgt, item = "目標價＝現價", rnames.get(a, a)
                outs = [("目標價＝現價", rv(c_sol, f"現價所需：{a}"))] + [(hdr[cc].split("（")[0], rv(cc, f"{hdr[cc]}：{a}")) for cc in (c_up, c_dn) if cc]
            else:                                                  # 版式二：A＝「支持現價所需的 X」
                m = re.match(r"^(支持現價（目標價＝現價）|支持現價|評等升一級（[^）]*）|評等降一級（[^）]*）|升一級|降一級)所需的?", a)
                tgt = ("目標價＝現價" if "現價" in m.group(1) else m.group(1).split("（")[0].replace("評等", "")) if m else a
                item = a[m.end():] if m else a
                outs = [(tgt, rv(c_sol, f"反解值：{a}"))]
            if "加權目標價" in a:
                continue
            for tg, sv in outs:
                rr.append([esc(tg), esc(short(item, 50)), fz(base, base, item), fz(sv, base, item, nt)])
    zero = [r for r in rr if "現價" in r[0] and not r[0].startswith(("升", "降"))]
    if zero:
        txt4 = f"<b>以模型現價 {F(px)}（{pxd}）反解：</b>" + "；".join(f"{r[1]}要 {r[3]}（模型 {r[2]}）" for r in zero[:3]) + "。"
        txt4 += " 最新收盤與模型現價相同，所需變動不變。" if abs(mv) < 0.005 else f" 最新收盤比模型現價 {spct(mv, 0)}，所需變動{'更大' if (mv > 0) == (rate in ('放空', '強力放空', '中立')) else '較小'}。"
    else:
        txt4 = "模型的反解表見下。" if rr else "模型沒有反解表。"
    rv_tab = None
    if not rr and "RevDCF" in s.idx:   # AI 軟體模型：RevDCF 頁（現價隱含什麼；封閉解）
        rrv = []
        for j in sorted(s.idx["RevDCF"]):
            a = lab(s, "RevDCF", j)
            v = raw("RevDCF", f"B{j}")
            if not a or not isinstance(v, float) or a.startswith(("檢查", "EV(m")):
                continue
            v = N("表4", f"RevDCF：{a[:50]}", "RevDCF", f"B{j}")
            isp = bool(re.search(r"率|成長|年增|÷ 現價|重估|占|WACC", a)) and "百分點" not in a and abs(v) < 5 and "倍" not in a and "P/S（TTM" not in a and "÷ 同業" not in a
            rrv.append([esc(short(a, 70)), pct(v, 1) if isp else fmt(v, 2 if abs(v) < 100 else 0) + (" 個百分點" if "百分點" in a else "")])
        if rrv:
            imp = [r for r in rrv if r[0].startswith("現價隱含")][:3]
            txt4 = (f"<b>以模型現價 {F(px)}（{pxd}）反推：</b>" + "；".join(f"{r[0]} {r[1]}" for r in imp) + "。") if imp else "模型 RevDCF 頁的反推結果見下表。"
            rv_tab = table(["項目（模型 RevDCF 頁）", "數值"], rrv)
    t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？", txt4,
               table(["反解目標", "要改的那一項", "模型", "反解值"], rr) if rr else (rv_tab or "<p>—</p>"),
               ("反推＝模型在情境 B 路徑上以封閉解求出「目標價等於現價」需要的值；用的是模型現價。" if rv_tab else "反解＝其他輸入不變，只改這一項、整本重算，找出讓目標價等於現價（或碰到評等邊界）的值；用的是模型現價，不是最新收盤。「找不到解」＝模型設定的搜尋範圍內沒有解。"), ("RevDCF 頁（封閉解；用模型現價）。" if rv_tab else "Recon 反解表。"))
    sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

    # ── 5 損益 ──
    Y7 = Y[:min(len(Y), 8)]
    def prow(nm, j, f_):
        q = re.search(r"(non-GAAP|Non-GAAP|非 GAAP|GAAP|調整後)", lab(s, "PL", j))
        out = [nm + (f"（{q.group(1)}）" if q and q.group(1) not in nm else "")]
        for cc, y in zip(COLS[:len(Y7)], Y7):
            v = raw("PL", f"{cc}{j}")
            out.append(f_(N("表5", f"{nm} {y}", "PL", f"{cc}{j}")) if isinstance(v, float) else esc(str(v)) if v is not None else "—")
        return out
    L = [("營收", j_rev["B"], lambda v: fmt(v, 1 if abs(v) < 1000 else 0))]
    for nm, j, f_ in (("毛利率", j_gm, lambda v: pct(v, 1)), ("營業利益", j_oi, lambda v: fmt(v, 1 if abs(v) < 1000 else 0)), ("營業利益率", j_om, lambda v: pct(v, 1)),
                      ("EBITDA", j_ebitda, lambda v: fmt(v, 1 if abs(v) < 1000 else 0)), ("稅後淨利（歸屬母公司）", j_np, lambda v: fmt(v, 1 if abs(v) < 1000 else 0)), (lab(s, "PL", j_eps) if j_eps else "EPS", j_eps, lambda v: fmt(v, 2))):
        if j:
            L.append((nm, j, f_))
    rows5 = [prow(nm, j, f_) for nm, j, f_ in L]
    if len(SCS) == 3:
        na = sum(1 for cc in COLS if isinstance(raw("PL", f"{cc}{j_rev['A']}"), float) and raw("PL", f"{cc}{j_rev['A']}") == raw("PL", f"{cc}{j_rev['C']}"))
    else:   # 只有基準情境：表頭標 A（實績）的年度數
        na = sum(1 for cc in COLS if re.search(r"A\s*$", str(s.idx["PL"][hdr_pl].get(cc, ""))))
    epsv = [v for v in (eps or []) if v is not None]

    take5 = f"營收 {Y[0]} {fmt(rev[0], 1)} → {Y7[-1]} {fmt(rev[len(Y7) - 1], 1)} {MU}"
    if om and i27 is not None and om[i27] is not None:
        take5 += f"；FY2027 營業利益率 {pct(om[i27], 1)}"
    if pe27:
        take5 += f"；最新收盤是 FY2027 每股盈餘的 {fmt(pe27, 1)} 倍"
    t5 = tcard("t6", "表 5", f"標準損益表（基準情境；{c.get('gaap', '公司採用的會計準則')}）", take5 + "。",
               table([MU] + Y7, rows5), f"前 {na} 欄三個情境相同（實績或公司指引），之後是模型預估。每股盈餘單位：{c.get("eps_un") or ("見列名" if j_eps and re.search(r"美元|人民幣|日圓|港元|韓元|歐元|克朗|英鎊", lab(s, "PL", j_eps)) else c["un"])}。", f"PL 第 {j_rev['B']} 列起（情境 B）。")
    ser = []
    if gm:
        ser.append({"name": "毛利率", "y": [None if v is None else v * 100 for v in gm[:len(Y7)]], "color": C[0], "label_pts": [0, len(Y7) - 1]})
    if om:
        ser.append({"name": "營業利益率", "y": [None if v is None else v * 100 for v in om[:len(Y7)]], "color": C[1], "label_pts": [0, len(Y7) - 1]})
    ok_ser = [x for x in ser if all(v is not None for v in x["y"])]
    c5 = card("c5", "圖 5", "利潤率往哪裡走？", f"基準情境的{'、'.join(x['name'] for x in ok_ser)}（{Y7[0]}–{Y7[-1]}）。",
              line_chart(Y7, ok_ser, "%（占營收）", split=max(na - 1, 0)), "實績與指引之後是模型基準情境。", "PL（情境 B）。") if ok_ser else ""
    sec5 = sec("s5", "5　損益") + c5 + t5

    # ── 6 驅動因子：營收分部 ──
    if segs:
        sser = []
        for j, a, _ in segs:
            nm = re.sub(r"[（(].*", "", a.replace("營收：", "").replace(" 營收", "").replace("營收", "").replace("用途：", "")).strip() or a
            y_ = []
            for cc, y in zip(COLS[:len(Y7)], Y7):
                v = raw("PL", f"{cc}{j}")
                y_.append(N("圖6", f"{nm} {y}", "PL", f"{cc}{j}") if isinstance(v, float) else 0.0)
            sser.append({"name": short(nm, 16), "y": y_})
        big = max(sser, key=lambda x: x["y"][len(Y7) - 1])
        c6 = card("c6", "圖 6", "營收由哪幾塊組成？", f"{Y7[-1]} 最大的一塊是「{esc(big['name'])}」{fmt(big['y'][-1], 1)} {MU}（占 {pct(big['y'][-1] / rev[len(Y7) - 1], 0)}）。" + (T(c["seg_note"]) if c.get("seg_note") else ""),
                  bar_chart(Y7, sser, MU, stacked=True, split=max(na - 1, 0)), "基準情境的分部營收（模型 PL 頁）；未揭露的年度為 0。", f"PL 第 {segs[0][0]}–{segs[-1][0]} 列（情境 B）。")
    else:
        c6 = ""
    c7 = "" if len(SCS) < 3 else card("c7", "圖 7", "三個情境的營收差多少？",
              f"{Y7[-1]} 營收：樂觀 {fmt(revS['A'][len(Y7) - 1], 1)}、基準 {fmt(rev[len(Y7) - 1], 1)}、保守 {fmt(revS['C'][len(Y7) - 1], 1)} {MU}。" + (T(c["scen_note"]) if c.get("scen_note") else ""),
              line_chart(Y7, [{"name": nm, "y": revS[sc][:len(Y7)], "color": col, "label_pts": [len(Y7) - 1]} for sc, nm, col in (("A", "樂觀", C[2]), ("B", "基準", C[0]), ("C", "保守", C[7]))], MU, split=max(na - 1, 0)),
              "三個情境的合併營收（模型 PL 頁各區塊）。", "PL（情境 A、B、C）。")
    sec6 = sec("s6", "6　驅動因子（含營收推導）", T(c.get("drv", ""))) + c6 + c7

    # ── 8 對帳 ──
    rr8 = []
    H8 = {"m": "B", "cs": ["C"], "c2": {}, "n": "E"}   # 預設版式：項目｜模型｜對照｜差距｜說明
    HW = r"^(本模型|模型|情境 ?B|情境 ?A|年度|指引|公司|共識|對照|差|說明|實績|市場|標記|來源)"
    for j in range(3, max(s.idx["Recon"]) + 1):
        a = lab(s, "Recon", j)
        if a and (a.startswith("反解") or re.match(r"^\d+[.．、]\s*反解", a)):
            break
        row = s.idx["Recon"].get(j, {})
        hs = {cc: str(v).strip() for cc, v in row.items() if cc in "BCDEFGH" and isinstance(v, str) and re.match(HW, str(v).strip())}
        if len(hs) >= 2:   # 表頭列：依欄名找模型、對照、說明欄
            g = lambda pat: next((cc for cc, h in sorted(hs.items()) if re.match(pat, h)), None)
            cs = [cc for pat in (r"^(指引低|指引下緣)", r"^(指引|公司)", r"^共識(?!口徑)", r"^(對照|實績|市場)") for cc, h in sorted(hs.items()) if re.match(pat, h)]
            hi = g(r"^(指引高|指引上緣)")
            H8 = {"m": g(r"^(本模型|模型|情境 ?B)"), "cs": list(dict.fromkeys(cs)), "c2": {cc: hi for cc in cs if re.match(r"^(指引低|指引下緣)", hs[cc])} if hi else {}, "n": g(r"^說明")}
            continue
        if not a or (notp and "目標價" in a) or not H8["m"] or not H8["cs"]:
            continue
        b_ = raw("Recon", f"{H8['m']}{j}")
        cc_ = next((cc for cc in H8["cs"] if isinstance(raw("Recon", f"{cc}{j}"), float)), None)
        if not isinstance(b_, float) or cc_ is None:
            continue
        H8["c"] = cc_
        H8["c2_"] = H8["c2"].get(cc_)
        c_ = raw("Recon", f"{cc_}{j}")
        b_ = N("表8", f"{a} 模型", "Recon", f"{H8['m']}{j}"); c_ = N("表8", f"{a} 對照", "Recon", f"{H8['c']}{j}")
        c2 = raw("Recon", f"{H8['c2_']}{j}") if H8["c2_"] else None
        c2 = N("表8", f"{a} 對照上緣", "Recon", f"{H8['c2_']}{j}") if isinstance(c2, float) else None
        nv = raw("Recon", f"{H8['n']}{j}") if H8["n"] else None
        nt = Sx("表8", f"{a} 說明", "Recon", f"{H8['n']}{j}") if isinstance(nv, str) else ""
        fz = lambda v: pct(v, 1) if abs(v) < 1.5 and ("率" in a or "占" in a or "份額" in a or "年增" in a or "成長" in a) else fmt(v, 2 if abs(v) < 100 else 0)
        rr8.append([esc(a), fz(b_), fz(c_) + (f"～{fz(c2)}" if c2 is not None and fz(c2) != fz(c_) else ""), esc(short(str(nt), 50))])
    t8 = tcard("t8", "表 8", "模型和公司指引、市場共識對得上嗎？", T(c.get("recon_take", "模型（基準情境）與公司指引、資料商共識、賣方目標價的對照；公司與賣方是有立場的一方，只作對照。")),
               table(["項目", "模型（基準）", "公司、共識或對照", "說明"], rr8) if rr8 else "<p>—</p>", "對照值多數是公司指引或資料商、賣方的數字（Interested-party），取得日期見說明欄。", "Recon 頁。")
    sec8 = sec("s8", "8　對帳") + t8

    # ── 9 資料狀態 ──
    t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"{pxd} 收盤 {F(px)}（模型評等 {rate_m}，投資建議 {rec_m}）"], ["本頁用的現價", f"{px2d} 收盤 {F(s.px2)}（{spct(up)}，{rate}）"],
                                          ["收支關卡", esc(gate)], ["模型資料截止", f"{pxd}；之後股價 {spct(mv, 0)}，目標價仍是模型當時的計算"]],
                          "本頁的上檔與評等用最新收盤；目標價是模型用當時資料（含同業倍數）算的。", "", "Val；README。")
    inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [esc(inval_model.replace("失效條件（可觀察）：", "模型列的失效條件：")), T(c["watch"])])
    pend = box("之後要滾進模型的事項（本頁沒有改模型）", [f"<b>股價與同業倍數</b>：模型現價是 {pxd} 的 {F(px)}，之後股價 {spct(mv, 0)}；同業倍數也是當時的報價，要重建模型才會更新。"] + [T(x) for x in c.get("pend", [])], cls="pend")
    sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

    if os.environ.get("FACTS"):
        import json as _j
        rdm = [lab(s, "README", j) for j in sorted(s.idx["README"]) if lab(s, "README", j)]
        _j.dump(dict(folder=key, name=P, vars=V, notp=notp, gate=gate, model_rate=rate_m, model_rec=rec_m, readme=rdm,
                     top_sens=[(v["name"], v["lo"], v["hi"], "估值面" if v["val"] else "營運面") for k_, v in s.pairs[:10]],
                     flips=[(x["label"], x["tp"]) for x in flips][:10], reverse=rr, recon=rr8, segments=[x[1] for x in segs] if segs else None,
                     pl_rows=[[str(x) for x in r] for r in rows5], years=Y7), open(os.environ["FACTS"], "w"), ensure_ascii=False, indent=1)
    banner = (f"<p>{P} 最新收盤 {fmt(px_real, 2)} {c['un']}，模型上檔空間 <b>{spct(up)}</b>（台股不公開目標價；本頁價格以最新收盤＝100 的指數表示），{rate}。" if notp else f"<p>{P} 最新收盤 {F(s.px2)} {UN}，模型加權目標價 <b>{F(tp)} {UN}（{spct(up)}）</b>，{rate}。") + f"{T(c['lede'])}</p>"
    obs = [f"<b>評等：{rate}。</b>{T(c['rate_note'])}",
           f"<b>為什麼{ {'強力買進': '看多', '買進': '看多', '中立': '中立', '放空': '看空', '強力放空': '看空'}[rate] }：</b>{T(c['why'])}",
           f"<b>證據：</b>{T(c['evid'])}",
           f"<b>風險：</b>{T(c['risk'])}",
           f"<b>最需要觀察：</b>{T(c['watch'])}"]
    tiles = [("最新收盤", fmt(px_real, 2) if notp else F(s.px2), c["un"] if notp else UN, px2d), ("加權目標價", F(tp), UN, f"上檔 {spct(up)}"), ] + ([("估值方法", "分部加總", "", "無單獨的兩法")] if (tp_dcf is None and tp_cmp is None) else [("現金流折現", F(tp_dcf), UN, sp(U(tp_dcf), 0)),
             (CMPN, F(tp_cmp), UN, sp(U(tp_cmp), 0))]) + [ ("三情境（樂觀／保守）", f"{F(tpS[0])}／{F(tpS[2])}", UN, "25%／50%／25% 加權"), (f"{pxd[5:]} 以來股價", spct(mv, 0), "", "模型現價日起")]
    foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 Yahoo Finance（{'實體 AI 地圖每週換價檔' if DIR == 'physical_ai' else 'AI 軟體地圖每週換價，已寫入模型'}）。估值與模型數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。重點觀察與命題中的公司公告、新聞數字已標來源。"
            "本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果；「我們怎麼看」與重點觀察是研究判讀，市場怎麼想屬推論。")
    if bad:
        print("WARN checks not zero:", bad[:3])
    build(s, f"{c['title']}（{c['code']}）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec8 + sec9, foot, out_html, out_json, ver="v2.0", rec=False,
          navs=[("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s8", "8 對帳"), ("s9", "9 資料狀態")])
    return dict(rate=rate, up=up, tp=tp, px=s.px2, segs=[x[1] for x in segs] if segs else None)


if __name__ == "__main__":
    print(make(sys.argv[1], sys.argv[2], sys.argv[3]))
