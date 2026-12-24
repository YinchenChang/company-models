"""評等檢查關卡：從現行成品讀出檢查要用的事實。只讀，不改任何模型。

一檔一個 dict。評等、現價、目標價讀三張地圖的 data.json（同 markets/stock_pages/refresh_px.py 的 quotes()，不另抄一份）；
驅動因子的標記與敏感度讀各模型成品的 In／Sens 頁；歷年營收與利益率讀 PL、Hist 頁；最近一季讀 Q 頁。
讀不到的一律留 None，由 gate.py 判「無法判定」，不臆造。
"""
import csv, json, os, re, sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, "markets", "stock_pages"))
import refresh_px as R  # noqa: E402

rating = R.rating
PREFIX = {"AI 算力地圖": "", "實體 AI 地圖": "physical_ai/", "AI 軟體地圖": "software_ai/"}
num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)
rd = lambda p: list(csv.DictReader(open(p, encoding="utf-8-sig")))


# ---------- 名單 ----------
def universe():
    """[(地圖, 資料夾, 名稱, 代號, xlsx 相對路徑, quotes 的 tuple 或 None)]，跨圖列只算主圖一次。"""
    Q, out = R.quotes(), []
    hw = R.load("markets/invest_map/dist/data.json")
    name = {v["mfolder"]: v["name"] for v in hw["valuation"]}
    ph = R.load("physical_ai/map/dist/data.json")
    pn = {p["tk"]: p["name"] for p in ph["positions"]}
    sw = R.load("software_ai/map/dist/data.json")
    src = [("AI 算力地圖", [(tk, m, name.get(m["folder"], m["folder"])) for tk, m in hw["models"].items()]),
           ("實體 AI 地圖", [(tk, m, pn.get(tk, m["folder"])) for tk, m in ph["models"].items()]),
           ("AI 軟體地圖", [(tk, m, m["name"]) for tk, m in sw["models"].items()])]
    for mp, items in src:
        for tk, m, nm in items:
            p = f"{PREFIX[mp]}{m['folder']}/dist/{m.get('xlsx')}"
            if m.get("xlsx") and os.path.exists(os.path.join(ROOT, p)):
                q = Q[mp].get(m["folder"])
                if q is None and mp == "實體 AI 地圖":        # 台股依地圖規格不公開目標價；由上檔空間換回來，只供本機檢查
                    v = ph["valuation"].get(tk) or {}
                    if v.get("close") and v.get("up") is not None:
                        q = (v["ccy"], v["close"], v["close_date"], v["close"] * (1 + v["up"]), v.get("mpd"), m["ver"], v.get("tier") == "收支不足")
                out.append((mp, m["folder"], re.sub(r"（.*", "", nm), tk, p, q))
    return out


# ---------- 期間與營收 ----------
EST = re.compile(r"E$|E（|模型|指引|假設|錨點|財測|計畫|預測|預估|推估|目標|合計|隱含|展望|年增|YoY|QoQ|季增")


def _yr(s):
    s = int(s)
    return s + 2000 if s < 100 else s


def period(h):
    """欄名 → (種類 Q／H1／9M／FY, 年, 季)；看得出是預估的欄回 None。"""
    s = str(h).strip()
    if EST.search(s) and "實績" not in s:
        return None
    b = re.sub(r"（.*", "", s)
    for pat, yq in ((r"FQ([1-4])[-' ]?(\d\d)", 0), (r"(?:FY)?'?(20\d\d|\d\d) ?Q([1-4])", 1),
                    (r"([1-4])Q ?(?:FY|CY)?[ ']?(20\d\d|\d\d)", 0), (r"Q([1-4]) ?(?:FY|CY)?[ ']?(20\d\d|\d\d)", 0)):
        m = re.search(pat, b)
        if m:
            q, y = (m[2], m[1]) if yq else (m[1], m[2])
            return "Q", _yr(y), int(q)
    m = re.search(r"9M ?(?:FY)?[ ']?(20\d\d|\d\d)|(20\d\d) ?年 ?1–9 ?月", b)
    if m:
        return "9M", _yr(m[1] or m[2]), 3
    m = re.search(r"H1 ?(?:FY)?[ ']?(20\d\d|\d\d)|1H ?(?:FY)?[ ']?(20\d\d|\d\d)|(20\d\d)H1|^(?:FY)?(20\d\d|\d\d) ?年?(?:H1|1H|上半)", b)
    if m:
        return "H1", _yr(m[1] or m[2] or m[3] or m[4]), 2
    m = re.fullmatch(r"FY(20\d\d|\d\d)A?( 全年| 實績)?", b)
    return ("FY", _yr(m[1]), 4) if m else None


QREV = re.compile(r"^(合併|總|淨)?(營收|營業收入|總營收|營業額)($|（|合計|淨額|[:：]合計)|^(營收合計|集團營收|合計營收|營收總額|Revenue)|^(net_)?rev(enue)?$")
PREV = re.compile(r"^(合併營收|營收（|營收合計|總營收|營收$|集團營收|營業收入|合計營收|營收淨額)")
POP = re.compile(r"^(合併營業利益|營業利益|營業利潤|調整後營業利益|Non-GAAP 營業利益|營業損益)")
BADROW = re.compile(r"年增|占|率|成長|÷|檢查|差")


def q_revenue(rows):
    head, best, sec = None, {}, None
    for row in rows:
        t = next((v for v in row if isinstance(v, str)), "")
        if sum(v is not None for v in row) <= 2:      # 段落標題裡的年度，給只寫 Q1–Q4 的表頭用
            m = re.search(r"20\d\d", t)
            sec = m[0] if m else sec
        bare = sec and sum(bool(re.fullmatch("Q[1-4]", str(v).strip())) for v in row) >= 2
        ps = {i: period(f"{sec}{v.strip()}" if bare and re.fullmatch("Q[1-4]", v.strip()) else v) for i, v in enumerate(row) if isinstance(v, str) and len(v) < 60}
        ps = {i: v for i, v in ps.items() if v}
        if len(ps) >= 2:
            head = ps
        elif head and any(isinstance(v, str) and QREV.search(v.strip()) and not re.search("年增|占|率", v) for v in row[:2]):
            for i, k in head.items():
                if i < len(row) and num(row[i]):
                    best.setdefault(k, row[i])
    return best


def q_yoy(rows):
    """只揭露年增率、沒有去年同期金額的公司：讀「營收年增」那一列的實績欄。"""
    head, out = None, {}
    for row in rows:
        ps = {i: v for i, v in ((i, period(v)) for i, v in enumerate(row) if isinstance(v, str) and len(v) < 60) if v}
        if len(ps) >= 2:
            head = ps
        elif head and isinstance(row[0], str) and re.match(r"^(合併|總)?(營收|營業收入)(年增|YoY)", row[0].strip()):
            for i, k in head.items():
                if i < len(row) and num(row[i]) and abs(row[i]) < 20 and k[0] != "FY":
                    out.setdefault(k, row[i])
    return out


def annual(rows, pat):
    """逐年數列 {年: (值, 欄名)}；三情境頁取情境 B。"""
    head, scn, c = None, None, []
    for row in rows:
        for v in row[:2]:
            m = re.search(r"情境 ?([ABC])", str(v or ""))
            scn = m[1] if m else scn
        ys = {}
        for i, v in enumerate(row):
            if isinstance(v, str) or (isinstance(v, int) and 2015 <= v <= 2036):
                m = re.match(r"^(?:FY)?(20\d\d|\d\d(?=[AE（]|$))(A|E)?(?:$|（|實績|預測| ?全年)", str(v).strip())
                if m:
                    ys.setdefault(_yr(m[1]), (i, str(v)))
        if len(ys) >= 3:
            head = ys
        elif head and row and isinstance(row[0], str) and pat.match(row[0].strip()) and not BADROW.search(row[0]):
            s = {y: (row[i], h) for y, (i, h) in head.items() if i < len(row) and num(row[i])}
            if len(s) >= 3:
                c.append((scn, s))
    for want in ("B", None):
        for x in c:
            if x[0] == want:
                return x[1]
    return c[0][1] if c else {}


# ---------- 驅動因子 ----------
VALN = re.compile(r"β|WACC|折現|無風險|風險溢酬|ERP|永續|RONIC|權重|倍數|P/E|P/S|EV|本益比|股數|現價|股價|匯率|現金|負債|稅|非支配|股利|配息|終值|折價|計入|資本支出|折舊|營運資金|股本|庫藏|買回|投資收益|利息|業外|營業外|特別損益")
MARG = re.compile(r"向模型商|毛利|利益率|利潤率|淨利率|費用|成本|研發|SG&A|人事|薪酬|邊際|EBIT|獲利")
BORROW = re.compile(r"沿用[^。；]{0,12}模型|借自|比照|類比|參照同業|同業(平均|中位)|引用 ?OpenAI|OpenAI v0")


OWN = re.compile(r"^(公司|本公司|FY\d+|20\d\d 年)?[^。；]{0,8}(構成比|歷年|公司 ?FY|自家|FY\d+ [+−-]|前一年第|歷史（Hist)|^類比[：:]? ?[^。；0-9]{0,12}20\d\d")      # 類比的對象是公司自己的歷史或計畫，不算借來的


def is_borrowed(tag, src):
    if OWN.search(src) and not re.search(r"沿用[^。；]{0,12}模型|OpenAI v0", src):
        return False
    return tag.startswith("Analogy") or bool(BORROW.search(src))


SKIP = re.compile(r"資本支出|營運資金|折舊|估值|延伸期|永續|WACC|權重|P/E|倍數|股利|配息|稅率|β|稅後")


def kind(name):
    """這個輸入推動營收、利益率，還是只屬於估值與現金流（回 None）。"""
    if SKIP.search(name):
        return None
    if VALN.search(name) and not re.search(r"營收|年增|成長率（|利益率|毛利", name):
        return None
    return "利益率" if MARG.search(name) else "營收"


def inputs(d, folder):
    """{鍵: (名稱, 標記, 來源文字)}"""
    out = {}
    if "In" in d:
        for r in d["In"]:
            if len(r) > 7 and isinstance(r[0], str) and isinstance(r[6], str) and isinstance(r[1], str) and r[0] != "鍵":
                out[r[0].strip()] = (r[1], r[6].strip(), " ".join(str(x) for x in r[7:10] if x))
        return out
    for f, kn, nn in (("inp.csv", "key", None), ("in.csv", "name", "note_zh")):
        p = os.path.join(ROOT, folder, "data", "inputs", f)
        if os.path.exists(p):
            for r in rd(p):
                out[r.get(kn) or ""] = ((r.get("name") if nn is None else r.get(nn)) or "", r.get("tag") or "", " ".join(str(r.get(c) or "") for c in ("basis", "source", "range")))
            return out
    return out


clean = lambda t: re.sub(r"（.*|：.*|[ 　]|\d+%.*|(低|高)$", "", t.split("（")[0])


def by_name(name, I):
    """敏感度表只寫白話名稱、沒寫鍵時，用名稱對回輸入（要唯一）。"""
    n = clean(name)
    hit = [k for k, v in I.items() if len(n) >= 4 and len(clean(v[0])) >= 4 and (clean(v[0]).startswith(n) or n.startswith(clean(v[0])))]
    exact = [k for k in hit if clean(I[k][0]) == n]
    return exact[0] if len(exact) == 1 else hit[0] if len(hit) == 1 else None


def cases(d, folder, base, I):
    """{鍵: (名稱, [該鍵各案例的加權目標價])}；幾個輸入一起動的案例，只有該鍵沒有單獨案例時才用。"""
    out, joint = {}, {}
    head = rel = None
    for row in d.get("Sens", []):
        s = [str(v) if v is not None else "" for v in row]
        if "鍵" not in s and any("加權目標價相對基準" in x and "案" in x for x in s):
            head, rel = None, [i for i, x in enumerate(s) if "加權目標價相對基準" in x]
        elif rel and s[0] and any(i < len(row) and num(row[i]) for i in rel):
            k = by_name(s[0], I)
            if k:
                out.setdefault(k, (s[0], []))[1].extend(base * (1 + row[i]) for i in rel if i < len(row) and num(row[i]))
        elif "鍵" in s and any("目標價" in x for x in s):
            head = (s.index("鍵"), [i for i, x in enumerate(s) if "加權目標價" in x and not re.search("相對|變化|基準加權|差", x)]
                    or [i for i, x in enumerate(s) if re.match("[低高]案目標價", x)])
        elif head and len(row) > head[0] and isinstance(row[head[0]], str) and row[0]:
            ks = [k for k in re.split(r"[、,，／/＋+ ]+", row[head[0]].strip()) if k]
            tp = [row[i] for i in head[1] if i < len(row) and num(row[i])]
            for k in ks if tp else []:
                (out if len(ks) == 1 else joint).setdefault(k, (str(row[0]), []))[1].extend(tp)
    for k, v in joint.items():
        out.setdefault(k, v)
    for f in ("val_sens.yaml", "val_sens.json"):
        p = os.path.join(ROOT, folder, "data", f)
        if os.path.exists(p) and not out:
            if f.endswith("json"):
                cs = json.load(open(p, encoding="utf-8"))["cases"]
            else:
                import yaml
                cs = yaml.safe_load(open(p, encoding="utf-8"))["cases"]
            for c in cs:
                ks = set()
                for g in ("overrides_lo", "overrides_hi", "lo_set", "hi_set"):
                    ks |= set(c.get(g) or {})
                for g in ("lo_sets", "hi_sets"):
                    ks |= {re.split("[=.]", x)[0] for x in c.get(g) or []}
                for k in ks:
                    out.setdefault(k, (c["name"], []))[1].extend([c["tp_lo"], c["tp_hi"]])
    return out


def match_input(k, I):
    if k in I:
        return I[k]
    c = [v for x, v in I.items() if x.startswith(k + "_") or re.sub(r"_[ABC]$", "", k) == x]
    return c[0] if c else None


# ---------- 目標價的兩條腿 ----------
def legs(rows, tp, w):
    a = {"DCF": [], "Comparable": []}
    for r in rows:
        if r and isinstance(r[0], str):
            v = next((x for x in r[1:] if num(x)), None)
            for k in a:
                if v and v > 0 and r[0].strip().startswith(k) and "目標價" in r[0] and not re.search("上檔|÷|變化|差|占", r[0]):
                    a[k].append(v)
    best = None
    for x in a["DCF"]:
        for y in a["Comparable"]:
            for ww in ([w] if w is not None else []) + [0.5]:
                e = abs(ww * x + (1 - ww) * y - tp) / tp
                if e < 0.01 and (best is None or e < best[0]):
                    best = (e, x, y)
    return best[1:] if best else (None, None)


def read_book(path):
    wb = openpyxl.load_workbook(os.path.join(ROOT, path), data_only=True, read_only=True)
    return {n: [list(r) for r in wb[n].iter_rows(values_only=True)] for n in ("In", "Sens", "PL", "Q", "Hist", "Val") if n in wb.sheetnames}


def model_facts(u):
    mp, folder, name, tk, path, q = u
    full = PREFIX[mp] + folder
    f = dict(map=mp, folder=folder, key=full, name=name, tk=tk, file=path, px=None, px_date=None, tp=None, model_px=None, model_px_date=None, model_date=None, ccy=None, rating="無目標價")
    d = read_book(path)
    if q:
        f.update(ccy=q[0], px=q[1], px_date=q[2], tp=q[3], model_date=q[4], rating="收支不足" if q[6] else rating(q[3] / q[1] - 1), gate_short=q[6])
    I = inputs(d, full)
    f["n_in"] = len(I)
    # 模型自己用的現價與日期（In 頁 px、px_date）
    for r in d.get("In", []):
        if len(r) > 4 and r[0] in ("px", "px_date", "px_chf"):
            if r[0] == "px_chf" and num(r[4]):      # ABB：px 是換算成美元的現價，px_chf 才是掛牌幣別（與地圖同口徑）
                f["model_px"] = r[4]
            elif r[0] == "px" and num(r[4]) and f["model_px"] is None:
                f["model_px"] = r[4]
                m = re.search(r"(20\d\d-\d\d-\d\d)", str(r[1]))
                if m:
                    f["model_px_date"] = m[1]
            elif r[0] == "px_date" and hasattr(r[4], "strftime"):
                f["model_px_date"] = r[4].strftime("%Y-%m-%d")
    # 驅動因子
    drv = []
    if q:
        for k, (nm, tps) in cases(d, full, q[3], I).items():
            i = match_input(k, I)
            kd = kind(i[0] if i else nm)
            if not i or not kd or not i[1].startswith(("Analogy", "Assumed")):
                continue
            # 與模型自己的基準比，避免地圖收盤較新時的價差影響
            swing = max(abs(t / q[3] - 1) for t in tps)
            flip = sorted({rating(t / q[1] - 1) for t in tps} - {f["rating"]})
            drv.append(dict(key=k, name=re.sub(r"（(低|高)）$", "", i[0])[:60], tag=i[1], kind=kd, swing=swing, flip=flip,
                            borrowed=is_borrowed(i[1], i[2]), src=i[2][:160]))
    # 成長類輸入是借來或假設、但估值敏感度表沒有測過的：不知道它多重要，一律列出（Anthropic v0.2.6 的 api_gn_2027 就屬這種）
    done = {x["key"] for x in drv}
    for k, (nm, tag, src) in ({} if any(x["kind"] == "營收" for x in drv) else I).items():      # 表裡已有測過的營收假設時，其餘小項不列
        if q and not re.search("員工|免費", nm) and k not in done and tag.startswith(("Analogy", "Assumed")) and kind(nm) == "營收" and re.search("年增|成長|增率|增長", nm) \
                and not re.search(r"_[ACac]$|_(hi|lo)$|(20)?(2[0-6]|2[89]|3\d)$|^g29_|^fade_|tail", k) and not re.search("情境 ?[AC]|樂觀|保守|對照|展示", nm):
            if any(k.startswith(d_) or re.sub(r"_[Bb]$", "", k) == d_ for d_ in done):
                continue
            drv.append(dict(key=k, name=nm[:60], tag=tag, kind="營收", swing=None, flip=[], borrowed=is_borrowed(tag, src), src=src[:160]))
    f["drivers"] = sorted(drv, key=lambda x: -(x["swing"] or 0))
    # 營收與利益率
    pl, hist = annual(d.get("PL", []), PREV), annual(d.get("Hist", []), PREV)
    qr = q_revenue(d.get("Q", []))
    for r in rd(os.path.join(HERE, "data", "actuals_extra.csv")):
        if r["key"] == full:
            qr[(r["kind"], int(r["year"]), int(r["q"]))] = float(r["revenue"])
    for y in {k[1] for k in qr}:      # 只揭露累計數的公司：用相減、相加補出單季與累計
        a = lambda k_, q_: qr.get((k_, y, q_))
        for new, plus, minus in ((("Q", 2), ("H1", 2), ("Q", 1)), (("Q", 3), ("9M", 3), ("H1", 2))):
            if a(*new) is None and a(*plus) and a(*minus) and a(*plus) > a(*minus):
                qr[(new[0], y, new[1])] = a(*plus) - a(*minus)
        if a("H1", 2) is None and a("Q", 1) and a("Q", 2):
            qr[("H1", y, 2)] = a("Q", 1) + a("Q", 2)
    f["rev"] = {y: v for y, (v, _) in pl.items()}
    for y, (v, _) in hist.items():
        if y < 2026:
            f["rev"].setdefault(y, v)
    anchor = [y for y, (_, h) in pl.items() if "錨點" in h]
    act = [y for y, (_, h) in pl.items() if re.search(r"\dA", h) and y >= 2026]
    qs = sorted((k for k in qr if k[0] != "FY"), key=lambda k: (k[1], k[2], k[0] == "Q"))
    n = anchor[0] if anchor else qs[-1][1] if qs and qs[-1][1] in f["rev"] else max(act) if act else 2026
    f["fy"] = n
    f["complete"] = n in act or bool(qs and qs[-1][1] == n and qs[-1][2] == 4)
    g = lambda y: f["rev"][y] / f["rev"][y - 1] - 1 if y in f["rev"] and f["rev"].get(y - 1, 0) > 0 else None
    f["g_model"] = g(n + 1)
    lab = lambda k: f"FY{k[1]} {'第 %d 季' % k[2] if k[0] == 'Q' else {'H1': '上半年', '9M': '前三季'}[k[0]]}年增，實績"
    pair = lambda z: {k: z[k] / z[(k[0], k[1] - 1, k[2])] - 1 for k in z if k[0] != "FY" and z.get((k[0], k[1] - 1, k[2]), 0) > 0 and k[1] >= n - (k[2] == 4)}
    yy = pair(qr) or {k: v for k, v in q_yoy(d.get("Q", [])).items() if k[1] >= n - (k[2] == 4)} or pair(q_revenue(d.get("Hist", [])))
    f["g_alts"] = []
    for typ in (("Q",), ("H1", "9M")):      # 最近一季、最近累計，各取一個
        c = sorted((k for k in yy if k[0] in typ), key=lambda k: (k[1], k[2]))
        if c:
            f["g_alts"].append((yy[c[-1]], lab(c[-1])))
    if not f["g_alts"]:
        f["g_alts"] = [(g(n), f"FY{n} 全年實績" if f["complete"] else f"FY{n} 全年估計，含財測或模型估計")] if g(n) is not None else []
    lq = [k for k in qs if k[0] == "Q"]
    if not lq:      # 季度數字放在 Hist 頁的模型
        qr = q_revenue(d.get("Hist", []))
        lq = sorted((k for k in qr if k[0] == "Q"), key=lambda k: k[1:])
    f["runrate"], f["runrate_q"] = (qr[lq[-1]] * 4, f"FY{lq[-1][1]}Q{lq[-1][2]}") if lq else (None, None)
    if f["runrate"] and f["rev"].get(n) and not 0.6 < f["runrate"] / f["rev"][n] < 3:      # 單位不同或讀錯列就不用
        f["runrate"] = None
    op = annual(d.get("PL", []), POP)
    m = lambda y: op[y][0] / f["rev"][y] if y in op and f["rev"].get(y) else None
    f["m_act"], f["m_model"] = m(n), m(n + 1)
    for r in rd(os.path.join(HERE, "data", "actuals_adjust.csv")):      # 剔除併購與一次性項目
        if r["key"] == full and int(r["fy"]) == n:
            f["g_alts"] = [(float(r["growth"]), r["label"])]
            f["m_act"] = float(r["op_margin"]) if r["op_margin"] else f["m_act"]
            f["g_model"] = float(r["g_model"]) if r["g_model"] else f["g_model"]
            f["runrate"] = None
    f["g_act"], f["g_src"] = f["g_alts"][0] if f["g_alts"] else (None, "")
    # 兩條腿
    w = next((r[4] for r in d.get("In", []) if len(r) > 4 and r[0] in ("w_dcf", "wdcf", "w_DCF") and num(r[4])), None)
    f["dcf"], f["comp"] = legs(d.get("Val", []), q[3], w) if q else (None, None)
    # 每股口徑：淨利 ÷ EPS 的隱含股數逐年是否跳動
    ni = annual(d.get("PL", []), re.compile(r"^(稅後淨利（歸屬|歸屬母公司|淨利（歸屬|歸屬於母公司|稅後淨利|淨利$|淨利（)"))
    ep = annual(d.get("PL", []), re.compile(r"^(EPS|每股盈餘|稀釋 EPS|基本 EPS)"))
    sh = {y: ni[y][0] / ep[y][0] for y in ni if y in ep and abs(ep[y][0]) > 1e-9 and ni[y][0] / ep[y][0] > 0}
    f["sh_jump"] = [(y, sh[y] / sh[y - 1]) for y in sorted(sh) if y - 1 in sh and n - 1 <= y <= n + 1]
    return f


def all_facts(keys=None):
    from multiprocessing import Pool
    U = [u for u in universe() if not keys or PREFIX[u[0]] + u[1] in keys or u[1] in keys]
    with Pool() as p:
        return p.map(model_facts, U, chunksize=2)
