"""實體 AI 地圖 v0.1 版個股模型（physical_ai/<資料夾>/dist）的通用閱讀頁 v2.0（2026-12-19 起）。
資料只來自該公司 dist/ 的個股模型活頁簿（計算程式輸出）與實體 AI 地圖的每週收盤檔（physical_ai/map/data/prices.csv）。
不讀任何舊 HTML、html.json、版面程式。版面同 Novanta 等 v2.0 頁：先講結論，圖 1 回答「現價相當於模型的哪一種算法」，論述併入命題段與重點觀察。
各檔專屬的文字（命題論述、為什麼看多／看空、證據、風險、最需要觀察）放在 pai_cfg.py；文字裡會隨股價變的數字用 {px}、{up} 這類代號，由本程式代入。
用法（在 company-models 根目錄）：python3 markets/stock_pages/src/pai.py <資料夾> 輸出.html 清單.json"""
import sys, re, csv, os, itertools
from swp import *
RCOL["收支不足"] = "#8e6bbf"
RCOL["暫停評等"] = "#5f6368"
import glob as _g, importlib.util as _iu
CFG = {}
for _f in sorted(_g.glob(os.path.join(os.path.dirname(os.path.abspath(__file__)), "pai_cfg", "*.py"))):
    _sp = _iu.spec_from_file_location("cfg_" + os.path.basename(_f)[:-3], _f); _m = _iu.module_from_spec(_sp); _sp.loader.exec_module(_m)
    CFG[os.path.basename(_f)[:-3]] = _m.C

REPO = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
_sp_csv = os.path.join(REPO, "physical_ai/map/data/suspended.csv")
SUSP = {r["代號"] for r in csv.DictReader(open(_sp_csv, encoding="utf-8"))} if os.path.exists(_sp_csv) else set()   # 地圖暫停評等的公司：頁首列「暫停評等」，規則算出的評等只供參考

# 估值面另加的鍵（swp.VAL 沒列、但屬估值方法、同業倍數口徑或資產負債表設定的鍵；2026-12-19 核對 J 的 B-11、B-17）
VAL2 = {"ps_db", "ps_ex_crwd", "peer_ps", "ps_med_in", "ps_nci_flag", "ps_only", "psg_only", "ps_ovr", "ps_use_db", "cmp_gp", "rm_adj", "ev_med", "cmp_sbc",
        "ext_on", "ext_cx", "ext_only_cx0", "sbc_conv", "sh_out", "cash_hc", "cash_x", "cash_v", "nci_v", "nci_mode", "lease_on", "lease_x", "lease_v", "lease_op"}


def is_val2(key):
    return is_val(key) or any(p in VAL2 for p in re.split(r"[,、+:]", str(key)))


# 估值面的一般規則（2026-12-19 核對 M 的 M-2）：鍵不在清單內時，看輸入名稱（去掉括號說明）是否屬估值方法、同業倍數口徑、
# 折現率、終值、權重、股數與稀釋、資產負債表項目（淨現金、金融資產、有價證券、持股、非控制權益）、稅率等。
# 「倍數」單獨出現時多半是營運量（token 倍數、相對線模型的倍數、成長倍數），只有和估值字樣同時出現才算估值面。
VAL_KW = re.compile(r"相對倍數|倍數調整|同業|P ?[/／] ?[ESB](?![A-Za-z])|PSG|本益比|EV ?[/／]|企業價值|權重|折現率|WACC|β|風險溢酬|終值|永續|RONIC|新投資報酬率"
                    r"|股數|稀釋|RSU|PSU|選擇權|沒收|庫藏股|買回|回購|增資|發行價|股利|配息|派息|股本|計入比例|控股折價|有息負債|淨負債|債務|淨現金|現金折減|交割現金|金融資產|金融商品|有價證券|長期投資|策略(性)?投資|投資計入|非營業|非營運"
                    r"|持股|非控制權益|少數股權|股權價值|匯率口徑|稅率|可轉債|converted|加回股票薪酬|股票薪酬加回|是否加回")
VAL_KW2 = re.compile(r"(現金|金融資產|理財|投資).{0,12}收益率|權益法投資(?!.*(收益|損益))|倍數(相對|的分母)|群組倍數")


def is_val3(key, name=""):
    """估值面判斷：鍵清單（swp.VAL＋VAL2）或名稱關鍵字（VAL_KW、VAL_KW2）。名稱先去掉括號內的說明（「股票薪酬占營收（DCF 加回對照用）」仍算營運面）。"""
    nm = re.sub(r"（[^）]*）|\([^)]*\)", "", str(name)).split("｜")[0]   # 「｜」之後是說明（「…｜上界：只動成本端價格；聯動案另列」）
    if all(p.startswith("fx") for p in re.split(r"[,、+:\s]+", str(key)) if p) and "口徑" not in nm:
        return False   # 匯率把營收、成本換成報表幣別，屬營運面（swp.VAL 列了 fx；只有「匯率口徑」這類估值換算設定才算估值面）
    return is_val2(key) or bool(VAL_KW.search(nm) or VAL_KW2.search(nm))


# 組合案與診斷案（2026-12-19 核對 M 的 M-1）：圖 3、圖 4 只放一次改一項輸入的單項；下列一律移到圖 1b。
# 組合案＝鍵含兩個以上的輸入代號（以「,」「、」「+」「:」或空白分隔；「ps_only」「off」「db」這類讀數或開關值、數字不算代號），
# 或屬疊加類鍵（best_stack、cost_link、scn_collapse、hw_down、end_*、joint:*），或名稱（去掉括號說明）帶聯動、疊加、雙高、同時、同取、全取、全關、合併案、兩者、「且」。
# 診斷案＝只用某一情境、情境權重全給某一情境（不是輸入，是情境檢視）。
VARIANT = {"off", "on", "zero", "db", "even", "front", "ps_only", "psg_only", "db_quarter", "hi", "lo", "high", "low", "one"}
COMBO_KEYS = {"best_stack", "cost_link", "scn_collapse", "hw_down"}
COMBO_LAB = re.compile(r"聯動|疊加|雙高|雙低|同時|同取|全取|全關|合併案|兩者|且")
DIAG_LAB = re.compile(r"^只用情境|權重全給")


def case_kind(key, name):
    nm = re.sub(r"（[^）]*）|\([^)]*\)", "", str(name)).split("｜")[0]
    k = str(key)
    if DIAG_LAB.search(nm) or re.fullmatch(r"scn_w[ABC]", k):
        return "診斷"
    codes = {p for p in re.split(r"[,、+:\s]+", k) if re.fullmatch(r"[A-Za-z][A-Za-z0-9_]*", p) and p not in VARIANT}
    if len(codes) >= 2 or k in COMBO_KEYS or k.startswith(("end_", "joint")) or COMBO_LAB.search(nm):
        return "組合"
    return None


def reclass(s, extra_val=()):
    """把 s.sens_rows 依 case_kind／is_val3 重新歸類並重排 s.pairs（給用 swp.sens_wide 讀敏感度的產生程式，例如 paloalto.py）。"""
    for x in s.sens_rows:
        x["val"] = str(x["key"]) in extra_val or is_val3(x["key"], x["name"])
        x["kind"] = case_kind(x["key"], x["name"])
    pairs = {}
    for x in s.sens_rows:
        if x["kind"] or x["side"] not in ("低", "高"):
            continue
        p = pairs.setdefault(x["key"], {"name": x["name"], "lo": None, "hi": None, "val": x["val"]})
        k = {"低": "lo", "高": "hi"}[x["side"]]
        if p[k] is None:
            p[k] = x["rel"]
    s.pairs = sorted(pairs.items(), key=lambda t: -max(abs(t[1]["lo"] or 0), abs(t[1]["hi"] or 0)))


RN = {}   # In 頁的「代號 → 白話標籤」（make() 讀模型時填入）


def short(nm, n=24, keep=False):
    """同 swp.short，但「ERP」只在指股權風險溢酬時才換（SAP 的 ERP 是企業資源規劃）；並去掉換字後重複的詞（「相對倍數 相對倍數」）。"""
    s = re.sub(r"（[^）]*）", "", nm).strip()
    if "風險溢酬" in s:
        s = re.sub(r"\s*\bERP\b\s*", " ", s).strip()
    elif re.fullmatch(r"ERP(\s*[0-9.%／/±＋+−-]+.*)?", s):
        s = s.replace("ERP", "股權風險溢酬", 1)
    s = s.replace("RevDCF", "\x00")   # 「RevDCF」是反向 DCF，不可再被下一行換成「Rev現金流折現」（核對 M 的 M-5）
    for k, v in (("WACC", "折現率"), ("RONIC", "新投資報酬率"), ("rel_mult", "相對倍數"), ("DCF", "現金流折現"), ("Comparable", "同業比較"), ("P/S", "股價營收比"), ("P／S", "股價營收比")):
        s = s.replace(k, v)
    s = s.replace("\x00", "反向 DCF")
    s = re.sub(r"(?<![A-Za-z0-9_])wacc_adj(?![A-Za-z0-9_])", "折現率調整", s)
    tok = r"(?<![A-Za-z0-9_])[a-z][a-z0-9]*_[a-z0-9_]*[a-z0-9](?![A-Za-z0-9_])"
    if keep:   # 說明欄的原文：代號換成 In 頁的白話標籤（找不到就照原文）
        s = re.sub(tok, lambda m: short(RN[m.group(0)], 20) if m.group(0) in RN else m.group(0), s)
    else:
        s = re.sub(rf"\s+{tok}\s|\s*{tok}\s?", "", s).replace("以另估", "另估").replace("向收斂", "收斂").strip() or s   # 「是否向 sbc_term 收斂」去掉代號後不留「向」   # 其餘模型內部代號（如 ps_only、rm_adj、hwx_27）不顯示
    s = re.sub(r"(\S{2,})\s+\1(?![^\s（(＝=：:，,、；])", r"\1", s)   # 換字後重複的詞（核對 M 的 S-6：後面接＝、：等標點也去重）
    s = re.sub(r"(\S*?)([^\x00-\x7f]{4,})\s+\2", r"\1\2", s)   # 「歷史相對倍數 相對倍數調整係數」：後一詞開頭重複前一詞結尾（4 個中文字以上）時併成一詞
    return s[:n] + ("…" if len(s) > n else "")


def decode(a):
    """表格裡照抄的模型列名：去掉內部代號（rel_mult 換成「相對倍數」，其餘如 ps_only 不顯示），不截字、不去括號。"""
    t = re.sub(r"(?<![A-Za-z0-9_])rel_mult(?![A-Za-z0-9_])", "相對倍數", a)
    t = re.sub(r"(?<![A-Za-z0-9_])wacc_adj(?![A-Za-z0-9_])", "折現率調整", t)
    tok = r"(?<![A-Za-z0-9_])[a-z][a-z0-9]*_[a-z0-9_]*[a-z0-9](?![A-Za-z0-9_])"
    t = re.sub(rf"\s+{tok}\s|\s*{tok}\s?", "", t).strip() or a
    t = re.sub(r"(\S{2,})\s+\1(?![^\s（(＝=：:，,、；])", r"\1", t)
    return re.sub(r"(\S*?)([^\x00-\x7f]{4,})\s+\2", r"\1\2", t)


SIDE = {"低": "（輸入調低）", "高": "（輸入調高）"}


def case_sfx(x):
    """圖 1b 換法名稱後綴：組合案、診斷案、單項的調低／調高，沒有方向的單項開關或對照值寫「（對照）」（核對 M 的 S-13）。"""
    return {"組合": "（組合案）", "診斷": "（診斷案）"}.get(x.get("kind")) or SIDE.get(x["side"], "（對照）")


def fig1(s, tp, base_rate, picks, extra_note=""):
    """同 swp.fig1（圖 1b），改用本檔的 short()。"""
    U = lambda v: v / s.px2 - 1
    byrow = {x["r"]: x for x in s.sens_rows}
    cases = [("模型目標價（基準）", tp)] + [(nm, byrow[r]["tp"]) for nm, r in picks]
    used = {r for _, r in picks}
    flips_all = [x for x in s.sens_rows if rating(U(x["tp"])) != base_rate]
    for x in sorted(flips_all, key=lambda x: -abs(x["rel"])):
        if x["r"] not in used and len(cases) < 13:
            cases.append((short(x["name"], 26) + case_sfx(x), x["tp"]))
            used.add(x["r"])
    rates = [rating(U(v)) for _, v in cases]
    up_fl = sum(1 for x in flips_all if x["tp"] > tp)
    rows1 = [[nm, fmt(v, 1 if v < 1000 else 0), spct(U(v)), rspan(rt)] for (nm, v), rt in zip(cases, rates)]
    chart = hbar_chart(cases, s.un, colors=[RCOL[x] for x in rates], ref=(s.px2, f"最新收盤 {fmt(s.px2, 2 if s.px2 < 1000 else 0)}"), ml=330)
    return cases, rates, flips_all, up_fl, chart + fold(table(["換法", f"目標價（{s.un}）", "相對最新收盤", "照評等規則"], rows1), "展開各換法的目標價與評等")


def torn(items):
    """stocklib.tornado 的長條標籤會把所有「ERP」換成股權風險溢酬；SAP 的 ERP 是企業資源規劃（核對 M 的 M-4）。
    標籤先經本檔 short()（只在指風險溢酬時才換），畫完後把被 tornado 誤換的標籤改回原字。"""
    svg = tornado(items)
    for nm, _, _ in items:
        if "ERP" in nm:
            bad = re.sub(r"（[^）]*）", "", nm) if len(nm) > 24 else nm
            bad = bad.replace("ERP", "股權風險溢酬")
            svg = svg.replace(f">{esc(bad)}</text>", f">{esc(nm)}</text>")
    return svg


def tornado_cards(s, n=8):
    """同 swp.tornado_cards（圖 3、圖 4），改用本檔的 short()；沒有單項時寫明，不畫空圖。"""
    allp = [(short(v["name"]), v["lo"], v["hi"]) for k, v in s.pairs]
    opp = [(short(v["name"]), v["lo"], v["hi"]) for k, v in s.pairs if not v["val"]]
    vp = [(k, v) for k, v in s.pairs if v["val"]]
    op = [(k, v) for k, v in s.pairs if not v["val"]]
    sp = lambda v: "—" if v is None else spct(v)
    top3 = s.pairs[:3]
    t3 = "、".join(f"{short(v['name'])}（{sp(v['lo'])}／{sp(v['hi'])}）" for k, v in top3)
    nval3 = sum(1 for k, v in top3 if v["val"])
    if not allp:
        c3 = card("c3", "圖 3", "哪幾項最能推動目標價？（全部輸入）", "<b>模型的敏感度頁沒有一次只改一項的低案／高案</b>，只有組合或對照案（見圖 1b）。", "", "", "Sens 頁。")
    else:
        c3 = card("c3", "圖 3", "哪幾項最能推動目標價？（全部輸入）",
                  f"<b>影響最大的{'三' if len(top3) == 3 else len(top3)}項：{t3}</b>；其中 {nval3} 項是估值面的設定（折現率、倍數、權重等），{len(top3) - nval3} 項是營運面。",
                  torn(allp[:n]),
                  f"一次只改一項輸入、整本重算的加權目標價相對基準的變動；共 {len(s.pairs)} 項，圖上是影響最大的 {min(n, len(allp))} 項。「低案／高案」指輸入值的低與高，不代表目標價的低與高。只有一個方向的項目只畫一條。組合案與診斷案不在圖內（見圖 1）。",
                  "Sens 頁 D、E 欄。")
    o3 = "、".join(f"{short(v['name'])}（{sp(v['lo'])}／{sp(v['hi'])}）" for k, v in op[:3])
    if not opp:
        c4 = card("c4", "圖 4", "只看營運面的輸入，哪幾項最要緊？", "<b>模型的單項敏感度都是估值面的設定</b>，沒有營運面的單項。", "", "見圖 3。", "Sens 頁。")
    else:
        c4 = card("c4", "圖 4", "只看營運面的輸入，哪幾項最要緊？",
                  f"<b>營運面最大的{'三' if len(op[:3]) == 3 else len(op[:3])}項：{o3}</b>。",
                  torn(opp[:n]),
                  "從圖 3 的表裡去掉估值面的設定（折現率各項、永續成長、同業倍數與相對倍數、兩法權重、稅率、股數與資本結構開關、一次性事件）之後的排序。", "Sens 頁 D、E 欄。")
    return c3, c4, op, vp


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
        isy = lambda i: sum(1 for v in s.idx["PL"].get(i, {}).values() if isinstance(v, str) and re.match(r"FY20\d\d", v.strip()) and len(v.strip()) <= 16) >= 3   # 表頭列：至少三個年度欄（Nexon 的「FY2026 Q4 NOPAT」列不是表頭）
        hdr = next((i for i in list(range(j, j + 3)) + list(range(j - 1, j - 4, -1)) if isy(i)), None)
        if hdr is None:
            hdr = next(i for i in sorted(s.idx["PL"]) if isy(i))
        out[sc] = (j, end, hdr, sc)
    return out


def page_ver(key):
    """頁首版本讀 manifest.csv（出新版前先把該列版本加一）；還沒列入的新頁用 v2.0。"""
    p = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "manifest.csv")
    if not os.path.exists(p):   # 模型建置時會把本程式複製到暫存目錄執行（標普全球的頁面核對）
        p = "markets/stock_pages/manifest.csv"
    if not os.path.exists(p):
        return "v2.0"
    return next((r["version"] for r in csv.DictReader(open(p, encoding="utf-8")) if r["folder"] == key), "v2.0")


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
                    rows.append(dict(r=(i, side), key=str(key), side=side, label=f"{a.strip()}（{side}）", name=a.strip(), tp=tp, rel=rel, val=is_val2(key)))
        s.sens_rows = rows
        reclass(s)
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
                    rows.append(dict(r=(i, side), key=str(key), side=side, label=f"{a.strip()}（{side}）", name=a.strip(), tp=tp, rel=rel, val=is_val2(key)))
        s.sens_rows = rows
        reclass(s)
        return rows
    kc, tc = cols["鍵"], cols["加權目標價"]
    rc = cols.get("相對基準") or cols.get("加權目標價相對基準")
    dc = cols.get("方向")
    DIRS = {"低": "低", "高": "高", "輸入取低值": "低", "輸入取高值": "高"}
    rows = []
    for i in range(hdr + 1, 600):
        a, d, e = cells.get(f"A{i}"), cells.get(f"{tc}{i}"), cells.get(f"{rc}{i}")
        if not isinstance(a, str) or not isinstance(d, float) or not isinstance(e, float):
            continue
        key = cells.get(f"{kc}{i}")
        if key is None or str(key) in ("一致", "—", "-") or a.strip() == "基準":
            continue
        m = re.search(r"[：（](敏感度)?(低|高)）?$", a.strip())
        dv = cells.get(f"{dc}{i}") if dc else None   # 標籤沒有「：低／高」時，看「方向」欄（低／高、輸入取低值／輸入取高值）
        side = m.group(2) if m else DIRS.get(str(dv).strip(), "組合") if dv is not None else "組合"
        nm = re.sub(r"[：（](敏感度)?(低|高)）?$", "", a.strip()) if m else re.sub(r"：(低|高)(（[^）]*）)?$", r"\2", a.strip())   # 「相對倍數係數：低（歷史低／高）」
        nm = re.sub(r"\s*[（(]sens\.(low|high)[）)]|\s+sens\.(low|high)(?=[\s（(]|$)", "", nm).strip()   # 「相對倍數 sens.high（三分部同時）」的 sens.high 是案名，不是輸入名
        tp = s.N("圖1", f"敏感度：{a[:50]}", "Sens", f"{tc}{i}")
        rel = s.N("圖3", f"敏感度相對基準：{a[:50]}", "Sens", f"{rc}{i}")
        rows.append(dict(r=i, key=str(key), side=side, label=a.strip(), name=nm, tp=tp, rel=rel, val=is_val2(key)))
    s.sens_rows = rows
    reclass(s)
    return rows


def checks_card(s, cid, kind, extra_rows, take_extra, how_extra, src_extra):
    """同 swp.checks_card，但不為 0、在四捨五入差內（絕對值 ≤ 0.01）的格照實寫明，不寫「全部為 0」；有「反解值代入」列時寫明它不計（應等於現價）。"""
    n, bad, tiny, rcv, pos = 0, [], 0, False, []
    for sh in sorted(s.idx):
        for j, d in sorted(s.idx[sh].items()):
            a = d.get("A")
            if isinstance(a, str) and a.strip().startswith(("檢查", "核對")) and "反解值代入" in a:
                rcv = True
            if isinstance(a, str) and a.strip().startswith(("檢查", "核對")) and "應為 1" not in a and "反解值代入" not in a:
                for c, v in sorted(d.items()):
                    if c != "A" and isinstance(v, float):
                        n += 1
                        if (v <= 0) if ("應大於 0" in a or "應 > 0" in a) else (abs(v) > 0.01):
                            bad.append((sh, f"{c}{j}", a.strip(), v))
                        elif not ("應大於 0" in a or "應 > 0" in a) and v != 0:
                            tiny += 1
                        elif "應大於 0" in a or "應 > 0" in a:   # 設計上應大於 0 的檢查（例如三情境分化）：另計，不寫成「為 0」（核對 M 的 M-7）
                            pos.append(v)
    n = s.calc(kind, "核對格數", float(n), "各頁以「檢查／核對」開頭的列，數值格計數")
    z = "全部為 0" if not tiny else f"全部為 0 或在四捨五入差內（{tiny} 格不是 0，絕對值都不超過 0.01）"
    if pos:
        z = f"{fmt(n - len(pos), 0)} 格" + z.replace("全部為 0", "為 0", 1) + f"；{len(pos)} 格是標明應大於 0 的檢查（{'、'.join(fmt(v, 0 if abs(v) >= 100 else 2) for v in pos[:4])}{'等' if len(pos) > 4 else ''}，都大於 0，通過）"
    bt = z if not bad else f"{len(bad)} 格不為 0：" + "；".join(f"{sh}!{c}＝{fmt(v, 2)}" for sh, c, a, v in bad[:8]) + ("等" if len(bad) > 8 else "") + ("；其餘在四捨五入差內" if tiny else "") + ("；這幾格絕對值都不超過 0.05，屬分項四捨五入差" if all(abs(v) <= 0.05 for *_, v in bad) and not any("應大於 0" in a or "應 > 0" in a for _, _, a, _ in bad) else "")
    rows = [["模型版本", s.ver], ["核對格", f"{fmt(n, 0)} 格；{bt}"]] + extra_rows
    return tcard(cid, kind, "模型自己的核對列都通過嗎？這份資料多新？", f"模型版本 {s.ver}；{fmt(n, 0)} 格核對值{'：' if pos and not bad else ''}{bt}。" + take_extra,
                 table(["項目", "狀態"], rows), "核對格＝模型各頁以「檢查／核對」開頭的數值列（不含標明應為 1 的）。" + ("「反解值代入後的加權目標價」列應等於現價、不是 0，也不計。" if rcv else "") + how_extra, "各頁核對列；" + src_extra), bad


def fl_sum(rows, U, rate):
    """改變評等的敏感度：往哪個評等、估值面與營運面各幾項、影響最大的是哪幾項（依最新收盤，隨股價自動更新）。"""
    fl = [x for x in rows if rating(U(x["tp"])) != rate]
    if not fl:
        return "沒有任何一項改變評等"
    order = ["強力買進", "買進", "中立", "放空", "強力放空"]
    nmz = lambda g: list(dict.fromkeys(short(x["name"], 16) for x in sorted(g, key=lambda x: -abs(x["rel"]))))
    to = {}
    for x in fl:
        to.setdefault(rating(U(x["tp"])), []).append(x)
    vb = lambda r: "升為" if order.index(r) < order.index(rate) else "降為"
    if len(fl) == 1:   # 只有一項時寫出是哪一項，不用「都」（核對 M 的 S-3）
        x = fl[0]; r = rating(U(x["tp"]))
        return f"是「{short(x['name'], 20)}」{case_sfx(x)}，{vb(r)}{r}；屬{'估值面' if x['val'] else '營運面'}"
    if len(to) == 1:
        t1 = "都" + vb(list(to)[0]) + list(to)[0]
    else:
        t1 = "、".join(f"{vb(r)}{r} {len(g)} 項" + (f"（{'、'.join(nmz(g))}）" if r.startswith("強力") and len(nmz(g)) <= 2 else "") for r, g in sorted(to.items(), key=lambda t: order.index(t[0])))
    parts = []
    for v, nm in ((True, "估值面"), (False, "營運面")):
        g = [x for x in fl if x["val"] == v]
        if g:
            n_ = nmz(g)
            parts.append(f"{nm} {len(g)} 項（{'、'.join(n_[:2])}{'等' if len(n_) > 2 else ''}）")
    return f"{t1}；" + "，".join(parts)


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
        src_ = c.get("px_src") or "Yahoo Finance 收盤（AI 軟體地圖每週換價寫入模型 In 頁現價）"   # px_src：尚未接上每週換價的公司寫明現價出處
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
    if tp_dcf is None and tp_cmp is None:   # 情境表右側另有「加權」欄、沒有單獨的情境加權目標價列（發那科：DCF 情境目標價 E 欄、Comparable 相對倍數調整後 E 欄）
        def wcell(pats):
            for j in vj:
                a = lab(s, "Val", j)
                if a and any(re.match(p_, a) for p_ in pats):
                    cs = scen_cols(j); wc = chr(ord(cs[-1]) + 1)
                    hj = next((i for i in range(j, 0, -1) if isinstance(s.idx["Val"].get(i, {}).get(cs[0]), str) and re.match(r"情境 ?A", s.idx["Val"][i][cs[0]].strip())), None)
                    if hj and str(s.idx["Val"][hj].get(wc, "")).strip() == "加權" and isinstance(raw("Val", f"{wc}{j}"), float):
                        return wc, j
            return None, None
        wc, j = wcell([r"^DCF 情境目標價"])
        if wc:
            tp_dcf = N("估值", "現金流折現目標價（情境加權）", "Val", f"{wc}{j}")
        wc, j = wcell([r"^Comparable（相對倍數調整後"])
        if wc:
            tp_cmp, r_cmp = N("估值", "同業比較目標價（情境加權）", "Val", f"{wc}{j}"), j
    cmp_lab = lab(s, "Val", r_cmp) if r_cmp else ""
    CMP0 = bool(cmp_lab and re.fullmatch(r"(同業比較|Comparable)[（(]?[^（(]{0,8}目標價[）)]?", short(cmp_lab, 80).strip()))   # 列名沒有多說口徑，就不印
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
    cmpS, r_cmpS = vscen("表2", "同業比較", [r"^Comparable（未調整", r"^Comparable 未調整（", r"^分部加總每股價值", r"^Comparable 情境目標價", r"^Comparable 目標價（股權價值", r"^每股價值.*Comparable 主腿"])
    # 標示跟著取到的列走：列名寫明「未調整」才標（未調整）；情境加權後等於同業比較目標價者是相對倍數調整後（2026-12-24 更正，原先一律標未調整）
    cmpS_tag = ("（未調整）" if cmpS and "未調整" in str(lab(s, "Val", r_cmpS)) else
                "（相對倍數調整後）" if cmpS and tp_cmp and "分部加總" not in str(lab(s, "Val", r_cmpS)) and abs(0.25 * cmpS[0] + 0.5 * cmpS[1] + 0.25 * cmpS[2] - tp_cmp) <= abs(tp_cmp) * 0.002 else "")
    if c.get("cmp_row"):   # Val 頁有兩列都叫「未調整」時，指定進加權的那一列
        cmpS = [N("表2", f"同業比較 情境 {SC[i]}", "Val", f"{cc}{c['cmp_row']}") for i, cc in enumerate("BCD")]
        cmpS_tag = ""
    if tpS is None and dcfS and cmpS:
        wv, _ = vn("表2", "DCF 權重", [r"^DCF 權重"])
        if wv is not None:
            tpS = [calc("表2", f"情境目標價 {SC[i]}", wv * dcfS[i] + (1 - wv) * cmpS[i], "DCF 權重 × DCF ＋（1 − 權重）× 分部加總") for i in range(3)]
        elif "w_dcf" in _wb.defined_names:   # Val 頁沒有「DCF 權重」列、權重只在 In 頁具名範圍 w_dcf（發那科）
            wsh, wref = named("w_dcf")
            wv = N("表2", "DCF 權重（In 頁 w_dcf）", wsh, wref)
            tpS = [calc("表2", f"情境目標價 {SC[i]}", wv * dcfS[i] + (1 - wv) * cmpS[i], "w_dcf × DCF 情境目標價 ＋（1 − w_dcf）× 同業比較情境目標價") for i in range(3)]
            r_sc = None
    up =calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
    vrate = rating(up)   # 估值評等（只看上檔）
    # 收支關卡（與實體 AI 地圖 valuation 的 tier 同一規則）：關卡判定為不通過、且估值評等為買進以上者，頁面評等列「收支不足」
    gate_fail = str(gate).strip().startswith("不通過")
    rate = "收支不足" if gate_fail and vrate in ("強力買進", "買進") else vrate
    GF = rate != vrate
    gate_why = re.sub(r"^不通過[（(]?", "", str(gate).strip()).rstrip("）)").strip("：: ")
    if GF and not gate_why:   # 判定格只有「不通過」：補上判定用的合計與期間（Val 頁「入不敷出判定用」列；期間取「收支關卡：」列標籤）
        gv_, _ = vn("對帳", "入不敷出判定用合計（情境 B）", [r"^入不敷出判定用"])
        jl = next((j for j in vj if (lab(s, "Val", j) or "").startswith("收支關卡：")), None)
        per = re.sub(r"（.*$", "", lab(s, "Val", jl)[5:]) if jl else "五年自由現金流合計"
        if gv_ is not None:
            gate_why = f"情境 B {per} {fmt(gv_, 0).replace('-', '−')} {MU}"
    rate_lbl = f"估值面{vrate}，收支關卡不通過，評等為收支不足" if GF else rate   # 括號裡「（上檔，評等）」用
    su = c["tk"] in SUSP and DIR == "physical_ai"
    if su:
        rate, rate_lbl = "暫停評等", f"規則算出的結果是{vrate}，只供參考；評等暫停"
    if rate_m in ("強力買進", "買進", "中立", "放空", "強力放空"):
        assert rate_m == rating(tp / px - 1), (rate_m, tp / px - 1)
    mv = calc("命題", "模型現價日以來股價變動", s.px2 / px - 1, "最新收盤 ÷ 模型現價 − 1")
    if tpS is None:   # 直式：「情境 A 目標價」「情境 B 目標價」「情境 C 目標價」三列
        js = [next((j for j in vj if lab(s, "Val", j).startswith(f"情境 {x} 目標價") and isinstance(raw("Val", f"B{j}"), float)), None) for x in "ABC"]
        if all(js):
            tpS = [N("表2", f"情境目標價 {SC[i]}", "Val", f"B{j}") for i, j in enumerate(js)]
            r_sc = None
    if tpS is None:   # 橫式一列「情境目標價 A／B／C（加權…）」，A／B／C 在 B、C、D 欄（野村總研、NEC；上方表頭的情境欄位置不同）
        j = next((j for j in vj if re.match(r"^情境目標價 A／B／C", lab(s, "Val", j) or "") and all(isinstance(raw("Val", f"{cc}{j}"), float) for cc in "BCD")), None)
        if j:
            tpS, r_sc = s.row("表2", "情境目標價", "Val", j, "BCD", SC), j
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
    def rj(pre):
        j = next((j for j in sorted(s.idx["README"]) if lab(s, "README", j).startswith(pre)), None)
        if j is None:
            return None
        b = s.idx["README"][j].get("B")   # A 欄只有標題（「命題」「失效條件」）、內文在 B 欄（發那科）
        return f"B{j}" if str(s.idx["README"][j].get("A", "")).strip() == pre and isinstance(b, str) and len(b) > len(pre) else f"A{j}"
    r_th = rj("命題：") or rj("命題")   # 先找「命題：」開頭的列；「命題、結論與重點觀察的數字由公式…」是說明列
    thesis_model = Sx("命題", "模型命題（模型原文）", "README", r_th) if r_th else ""
    if not r_th and str(s.idx.get("Thesis", {}).get(1, {}).get("A", "")).startswith("命題"):   # 命題寫在 Thesis 頁首列（AppLovin）
        thesis_model = re.sub(r"^命題（[^）]*）：", "", Sx("命題", "模型命題（模型原文）", "Thesis", "A1"))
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
    j_om = find_in(s, B["B"], ["營業利益率"], exclude=("（無",))   # 「營業利益率（無 AI 營收基礎）」是推導列（LY），不是損益列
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
        if not a or any(x in a for x in ("年增", "檢查", "尾端", "參考", "份額", "比例", "占比", "售價", "銷量", "出貨", "每台", "毛利", "係數", "指數", "命題模組", "÷")):
            continue
        if "營收" not in a and not a.startswith("用途："):
            continue
        v = raw("PL", f"{cc_chk}{j}")
        if isinstance(v, float):
            cand.append((j, a, v))
    tot = raw("PL", f"{cc_chk}{j_rev['B']}")
    # 2026-12-26 起（重出的頁才生效）：單車營收、每台營收是單價不是分部；預測期全為 0 的空分部不列；
    # 先找加總與合併營收完全相等的組合，找不到才放寬到 0.3%（否則子列會和母分部重複堆疊，或單價混進營收）
    cand = [x for x in cand if not re.match(r"(單車|每車|每台)", x[1]) and any(isinstance(raw("PL", f"{cc}{x[0]}"), float) and raw("PL", f"{cc}{x[0]}") for cc in COLS)]
    segs = None
    for tol in (max(abs(tot) * 1e-7, 1e-6), max(abs(tot) * 0.003, 1e-6)):
        for k in range(len(cand), 1, -1):
            segs = next((comb for comb in itertools.combinations(cand, k) if abs(sum(x[2] for x in comb) - tot) <= tol), None)
            if segs or len(cand) > 14:
                break
        if segs:
            break
    if segs and any(x[1].startswith("用途：") for x in segs) and not all(x[1].startswith("用途：") for x in segs):
        segs = [x for x in segs if x[1].startswith("用途：")] or segs
    if not segs:   # 第二種版式：PL 頁有「分部營收…」標題列，分部列名沒有「營收」二字（SAP、Accenture、RELX 等）；取該段內加總等於合併營收的列
        ny = min(len(Y), 8)
        # 標題列：「分部營收…」要出現在列名開頭附近（Accenture 第 2 列的說明文字中段也提到分部營收，不是標題；核對 M 的 M-3）
        jh = next((j for j in sorted(s.idx["PL"]) if re.match(r"^.{0,8}分部營收", lab(s, "PL", j)) and not any(isinstance(raw("PL", f"{cc}{j}"), float) for cc in COLS)), None)
        cand2 = []
        if jh:
            for j in range(jh + 1, jh + 30):
                a = lab(s, "PL", j)
                if not a:
                    continue
                if a.startswith(("對帳", "檢查", "註")) or re.match(r"^情境 [ABC]", a):
                    break
                if any(x in a for x in ("合計", "營業利益", "命題子列", "年增", "率", "占比")) or re.search(r"毛利|費用|成本|其他收入|稅前|所得稅|淨利|EPS|每股", a):   # 損益表各列不是營收分部
                    continue
                if all(isinstance(raw("PL", f"{cc}{j}"), float) for cc in COLS[:ny]):   # 歷史年度「未找到」的子列不畫（畫出來會像是那幾年沒有營收）
                    cand2.append((j, a, raw("PL", f"{cc_chk}{j}")))
        for k in range(min(len(cand2), 12), 1, -1):
            segs = next((comb for comb in itertools.combinations(cand2, k) if abs(sum(x[2] for x in comb) - tot) <= max(abs(tot) * 0.003, 1e-6)), None)
            if segs:
                break

    # 三情境營收：PL 頁只認得基準情境時，另找「情境 A｜營收」「情境 C｜營收」列（同一頁下方），或 PL_A、PL_C 頁與基準同名的營收列
    def same_years(sh, j):
        hj = next((i for i in range(j, 0, -1) if sum(1 for v in s.idx[sh].get(i, {}).values() if isinstance(v, str) and re.match(r"FY20\d\d", v.strip()) and len(v.strip()) <= 16) >= 3), None)
        return hj is not None and all(re.sub(r"E$", "", str(s.idx[sh][hj].get(cc, "")).strip()) == y for cc, y in zip(COLS, Y))
    rev_alt = {}
    if len(SCS) < 3:
        for sc in "AC":
            hit = None
            jj = next((j for j in sorted(s.idx["PL"]) if re.fullmatch(rf"情境 {sc}｜(合併)?營收(（[^）]*）)?", lab(s, "PL", j))), None)
            if jj and same_years("PL", jj):
                hit = ("PL", jj)
            elif f"PL_{sc}" in s.idx:
                jj = next((j for j in sorted(s.idx[f"PL_{sc}"]) if lab(s, f"PL_{sc}", j) == lab(s, "PL", j_rev["B"])), None)
                if jj and same_years(f"PL_{sc}", jj):
                    hit = (f"PL_{sc}", jj)
            if hit:
                rev_alt[sc] = hit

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
        cands = [x for x in rows_ if x["key"] == k_ and x["side"] in ("低", "高") and not x.get("kind")]
        if not cands:
            continue
        x = max(cands, key=lambda x: abs(x["rel"]))
        picks.append((short(x["name"], 22) + {"低": "（輸入調低）", "高": "（輸入調高）"}[x["side"]], x["r"]))
    cases, rates, flips, up_fl, ch1 = fig1(s, tp, vrate, picks)
    to_mid = [x for x in rows_ if rating(U(x["tp"])) == "中立"]
    ttl = {"強力買進": "把關鍵假設換掉，強力買進撐得住嗎？", "買進": "把關鍵假設換掉，買進撐得住嗎？", "中立": "把關鍵假設換掉，評等會離開中立嗎？",
           "放空": "把關鍵假設換掉，放空撐得住嗎？", "強力放空": "把關鍵假設換掉，強力放空撐得住嗎？"}[vrate] if not GF else f"把關鍵假設換掉，估值面的{vrate}撐得住嗎？"
    n_same = sum(1 for x in rows_ if rating(U(x["tp"])) == vrate)
    same_bw = short(best["name"], 22) == short(worst["name"], 22)   # 最高、最低是同一項的高案與低案時，標明哪一案
    bw_sd = lambda x: ({"組合": "（組合案）", "診斷": "（診斷案）"}.get(x.get("kind")) or SIDE.get(x["side"])) or ("（輸入調低）" if re.search(r"sens\.low|低案|取低", x["label"]) else "（輸入調高）" if re.search(r"sens\.high|高案|取高", x["label"]) else "")
    bw_nm = lambda x: short(x["name"], 22) + (bw_sd(x) if same_bw else "")
    c1 = card("c1", "圖 1b", ttl,
              f"<b>模型一共試了 {len(rows_)} 個換法，{n_same} 個{'估值面' if GF else ''}維持{vrate}。</b>{'評等已暫停，這裡的評等都是規則算出的結果，只供參考。' if su else ''}目標價最高的換法是「{esc(bw_nm(best))}」{F(best['tp'])} {UN}（{rating(U(best['tp']))}），最低的是「{esc(bw_nm(worst))}」{F(worst['tp'])}（{rating(U(worst['tp']))}）；改變{'估值' if GF else ''}評等的有 {len(flips)} 個（往上 {up_fl} 個）。" + (f"收支關卡不通過（{esc(gate_why)}），估值面買進以上的換法，頁面評等都列收支不足。" if GF else ""),
              ch1, f"每一列是模型改一項輸入後整本重算的加權目標價；長條顏色＝用最新收盤 {F(s.px2)} {UN}（{px2d}）照評等規則算的{'估值' if GF else ''}評等{'（未套收支關卡）' if GF else ''}。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。本公司不讀算力層，沒有「量換低」的讀法。",
              "Val；Sens 頁各案。")

    # 圖 1：現價對各算法
    M2 = "分部加總（本模型沒有單獨的現金流折現與同業比較）" if (tp_dcf is None and tp_cmp is None) else f"現金流折現 {F(tp_dcf)}、{CMPN} {F(tp_cmp)}、兩法"
    ways = [("現金流折現（情境加權）", tp_dcf), (f"{CMPN}（情境加權）", tp_cmp), ("模型目標價（分部加總）" if (tp_dcf is None and tp_cmp is None) else "模型目標價（兩法加權）", tp)] + [(f"只看{SC[i]}情境", tpS[i]) for i in (0, 2)] + [(f"所有換法裡最高：{short(best['name'], 16)}{case_sfx(best)}", best["tp"]), (f"所有換法裡最低：{short(worst['name'], 16)}{case_sfx(worst)}", worst["tp"])]
    ways = [w for w in ways if w[1] is not None]
    hi_w = max(ways, key=lambda t: t[1])
    above = [nm for nm, v in ways if v >= s.px2]
    if vrate in ("強力買進", "買進"):
        t0 = f"<b>{'連保守情境都高於現價' if tpS[2] >= s.px2 * 1.05 and (not dcfS or dcfS[2] >= s.px2) else f'保守情境只比現價高 {(tpS[2] / s.px2 - 1) * 100:.0f}%，而且不是兩種方法都高於現價' if tpS[2] >= s.px2 and dcfS and dcfS[2] < s.px2 else '保守情境大致等於現價' if tpS[2] >= s.px2 else '保守情境低於現價，基準情境以上都高於現價' if tpS[1] >= s.px2 else '只有樂觀情境高於現價'}。</b>{M2}加權 {F(tp)} {UN}，對最新收盤 {F(s.px2)}。"
        q0 = f"現價相當於模型的哪一種算法？{P}的上檔靠什麼？"
    elif vrate == "中立" and not above:   # 加權目標價仍在 −25% 以內，但所有算法都低於最新收盤
        t0 = (f"<b>沒有任何一種加權結果到得了現價，加權目標價仍在中立區間。</b>最高的是「{hi_w[0]}」{F(hi_w[1])} {UN}，最新收盤 {F(s.px2)}；{M2.rstrip('、兩法')}。")
        q0 = f"現價相當於模型的哪一種算法？"
    elif vrate == "中立":
        t0 = f"<b>現價落在模型的算法之間。</b>{M2}加權 {F(tp)} {UN}，對最新收盤 {F(s.px2)}；高於現價的有 {len(above)} 種。"
        q0 = f"現價相當於模型的哪一種算法？"
    else:
        t0 = (f"<b>{'沒有任何一種加權結果到得了現價' if not above else '下列算法裡只有「' + '、'.join(above) + '」到得了現價'}。</b>最高的是「{hi_w[0]}」{F(hi_w[1])} {UN}，最新收盤 {F(s.px2)}；{M2.rstrip('、兩法')}。")
        q0 = f"用哪一種算法，{P}才值現在的股價？"
    c0 = card("c0", "圖 1｜本頁最重要的一張", q0, t0,
              hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"最新收盤 {F(s.px2)}"), ml=250),
              "每一列是模型在那個算法、情境或換法下的 12 個月目標價；長條顏色＝用最新收盤算的評等。" + (f"顏色是估值評等；收支關卡不通過（{esc(gate_why)}），頁面評等為收支不足。" if GF else "") + ("" if CMP0 else f"{CMPN}的口徑：{esc(short(cmp_lab, 60))}。" if cmp_lab else "本模型以分部加總估值，沒有單獨的同業比較。" if tp_cmp is None else ""), "Val；Sens 頁各案。")

    i27 = iy.get("FY2027")
    pe_ok = (not c.get("no_pe")) and eps and i27 is not None and eps[i27] and eps[i27] > 0
    pe_fx = None
    if pe_ok and c.get("eps_fx"):   # 股價與每股盈餘幣別不同（港股報人民幣、ADR 報英鎊）：用模型的匯率把每股盈餘換成股價幣別
        fsh, fpre, fnm = c["eps_fx"][:3]
        fj = next(j for j in sorted(s.idx[fsh]) if lab(s, fsh, j).startswith(fpre))
        fcc = next(cc for cc in "BCDEFG" if isinstance(raw(fsh, f"{cc}{fj}"), float))
        pe_fx = (N("命題", fnm, fsh, f"{fcc}{fj}"), fnm, c["eps_fx"][3] if len(c["eps_fx"]) > 3 else "")
        pe27 = calc("命題", f"最新收盤 ÷（FY2027 每股盈餘 × {fnm}）（基準）", px_real / (eps[i27] * pe_fx[0]), f"最新收盤 ÷（PL 該列 FY2027 × {fnm}）")
    else:
        pe27 = calc("命題", "最新收盤 ÷ FY2027 每股盈餘（基準）", px_real / eps[i27], "最新收盤 ÷ PL 該列 FY2027") if pe_ok else None
    # ── 文字代號 ──
    V = dict(px=F(s.px2), px_date=px2d, tp=F(tp), up=spct(up), rate=rate, dcf=F(tp_dcf), cmp=F(tp_cmp), tpA=F(tpS[0]), tpB=F(tpS[1]), tpC=F(tpS[2]),
             mpx=F(px), mpx_date=pxd, mv=spct(mv, 0), un=UN, mu=MU, upA=sp(U(tpS[0]), 0), upC=sp(U(tpS[2]), 0), up_dcf=sp(U(tp_dcf), 0), up_cmp=sp(U(tp_cmp), 0), pe27=fmt(pe27, 1) if pe27 else "—", nsens=str(len(s.sens_rows)), nfl=str(sum(1 for x in s.sens_rows if rating(U(x["tp"])) != vrate)), vrate=vrate,
             upB=sp(U(tpS[1]), 0), rateA=rating(U(tpS[0])), rateB=rating(U(tpS[1])), rateC=rating(U(tpS[2])), fl_sum=fl_sum(s.sens_rows, U, vrate))
    # 文字欄也可以是函式 f(K)：需要依最新收盤判斷評等或讀敏感度列時用（K.sx(標籤) 取 Sens 一列；K.F／K.U／K.rating 同本頁）
    K = type("K", (), dict(s=s, V=V, F=staticmethod(F), U=staticmethod(U), rating=staticmethod(rating), rate=rate, vrate=vrate, tp=tp, px2=s.px2,
                            sx=staticmethod(lambda lab_: next(x for x in s.sens_rows if x["label"] == lab_))))
    # 本益比與同業倍數的口徑說明（核對 Q 的 S1）：文字在同一句裡把 {pe27} 與同業倍數並列時，句末自動補上期間與報價日的差
    fy_m = re.search(r"FY(\d{4})＝(\d{4}) 年 (.+?)至 (\d{4}) 年 ([^）]+)）", c.get("fy", ""))
    if fy_m:
        sh_ = 2027 - int(fy_m.group(1))
        pe_note = f"（口徑不同：同業是模型現價日 {pxd} 報價的未來 12 個月前瞻本益比，FY2027 是 {int(fy_m.group(2)) + sh_} 年 {fy_m.group(3).strip()}至 {int(fy_m.group(4)) + sh_} 年 {fy_m.group(5).strip()}）"
    elif pxd != px2d:   # 日曆年：期間大致相同，只差報價日
        pe_note = f"（同業倍數是模型現價日 {pxd} 的前瞻報價，本公司用 {px2d} 收盤）"
    else:
        pe_note = ""
    pe_fix = lambda t: re.sub(r"(\{pe27\} 倍[^。；]*?同業[^。；]*?)([。；])", lambda mm: mm.group(1) + pe_note.replace("{", "{{").replace("}", "}}") + mm.group(2), t, count=1)
    T = lambda t: t(K) if callable(t) else pe_fix(t).format(**V)

    sec1 = sec("s1", "1　命題與核心問題",
               f"<b>模型命題（模型原文）：</b>{esc(thesis_model.replace('命題：', '').rstrip('。'))}。{c.get('model_note', '')}<br><b>我們怎麼看：</b>{T(c['thesis'])}<br><b>核心問題：</b>{T(c['core'])}" + (f" {c['fy']}" if c.get("fy") else " 會計年度＝日曆年。")) + c0 + c1

    # ── 2 估值 ──
    SOTP = tp_dcf is None and tp_cmp is None   # 分部加總模型：只有一個目標價（核對 Q 的 S4）
    c2 = card("c2", "圖 2", "分部加總的目標價對最新收盤，在哪裡？" if SOTP else "三個目標價對最新收盤，各在哪裡？",
              (f"<b>本模型採分部加總</b>，沒有單獨的現金流折現與同業比較；加權目標價 {F(tp)} {UN}（{spct(up)}，{rate_lbl}）。" if (tp_dcf is None and tp_cmp is None) else f"<b>現金流折現 {F(tp_dcf)}（{sp(U(tp_dcf), 0)}）、{CMPN} {F(tp_cmp)}（{sp(U(tp_cmp), 0)}）</b>，兩法加權 {F(tp)} {UN}（{spct(up)}，{rate_lbl}）。"),
              hbar_chart([w for w in [("現金流折現", tp_dcf), (CMPN, tp_cmp), ("分部加總（加權目標價）" if SOTP else "兩法加權（主要目標價）", tp)] if w[1] is not None], UN, colors=[C[0], C[1], RCOL[vrate]], ref=(s.px2, f"最新收盤 {F(s.px2)}"), ml=230),
              "目標價是 12 個月後的價值，三個情境以 25%／50%／25% 加權。" + ("" if CMP0 else f"{CMPN}：{esc(short(cmp_lab, 80))}。" if cmp_lab else "本模型以分部加總估值，沒有單獨的同業比較。" if tp_cmp is None else ""), f"Val!B{r_tp} 起。")
    t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
               f"樂觀 {F(tpS[0])}、基準 {F(tpS[1])}、保守 {F(tpS[2])} {UN}；相對最新收盤 {sp(U(tpS[0]), 0)}／{sp(U(tpS[1]), 0)}／{sp(U(tpS[2]), 0)}。",
               table(["項目"] + SC, ([["現金流折現（12 個月後）"] + [F(v) for v in dcfS]] if dcfS else []) + ([[f"{CMPN}{cmpS_tag}"] + [F(v) for v in cmpS]] if cmpS else []) + [["情境目標價"] + [F(v) for v in tpS], ["相對最新收盤"] + [sp(U(v), 0) for v in tpS]]),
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
    RN.clear(); RN.update({k: v for k, v in rnames.items() if "_" in k})
    def fz(v, base, item, nt=""):
        if isinstance(v, str):
            return v if "無解" not in v else "找不到解"
        if v is None:
            return "—"
        if v == -1 and re.search(r"[−-]1＝|無解", str(nt or "")):
            return "找不到解"
        if isinstance(base, float) and base == 0 and "百分點" in item and abs(v) < 1:
            return fmt(v * 100, 1) + " 個百分點"
        if "乘數" in item and isinstance(base, float) and base == 1:
            return fmt(v, 2 if abs(v) < 100 else 0) + " 倍"
        if "P/B" in item and isinstance(base, float):
            return fmt(v, 2) + " 倍"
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
            if isinstance(nt, str):
                nt = re.split(r"[；;，]\s*驗證[：:]", nt)[0]   # 模型內部的重算驗證字串不上頁
            if hdr.get(c_sol, "").startswith("反解值"):            # 版式一：A＝反解目標，說明＝要改的那一項
                tgt, item = a, short(str(nt or ""), 40, keep=True)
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
                rr.append([esc(tg), esc(short(item, 50, keep=True)), fz(base, base, item), fz(sv, base, item, nt)])
    zero = [r for r in rr if "現價" in r[0] and not r[0].startswith(("升", "降"))]
    if zero:
        txt4 = f"<b>以模型現價 {F(px)}（{pxd}）反解：</b>" + "；".join((f"只改{r[1]}，找不到能讓目標價等於現價的值（模型 {r[2]}）" if r[3] in ("找不到解", "超出可行範圍") else f"{r[1]}要 {r[3]}（模型 {r[2]}）") for r in zero[:3]) + "。"
        txt4 += " 最新收盤與模型現價相同，所需變動不變。" if abs(mv) < 0.005 else f" 最新收盤比模型現價 {spct(mv, 0)}，所需變動{'更大' if (mv > 0) == (rate in ('放空', '強力放空', '中立')) else '較小'}。"
    else:
        has_rev = any("反解" in str(lab(s, "Recon", j) or "") for j in s.idx.get("Recon", {}))
        txt4 = "模型的反解表見下。" if rr else ("模型的反解在 Recon 頁（版式不同，本頁未拆成表；重點見上方「為什麼」）。" if has_rev else "模型沒有反解表。")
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
            # 單位跟列名最後的括號走（2026-12-19 核對：「平移 1 個百分點對股權價值的影響（US$M）」是金額，不是百分點）
            pp = a.rstrip().endswith(("（百分點）", "(百分點)"))
            lp = (re.findall(r"（([^）]*)）", a) or [""])[-1]
            un4 = lp.split("；")[-1].strip() if re.search(r"crore|US\$|EUR|€|HK\$|港元|港幣|人民幣|RMB|百萬|億|INR|JPY|KRW", lp) else ""
            lb4 = short(a, 70)
            if "股權價值" in lp:   # 「現價與 DCF 每股價值之差（股權價值；US$M）」是股權價值差，不是每股差
                lb4 = lb4.replace("每股價值之差", "股權價值之差")
            rrv.append([esc(lb4), pct(v, 1) if isp else fmt(v, 2 if abs(v) < 100 else 0) + (" 個百分點" if pp else (f" {un4}" if un4 and "每股" not in lp else ""))])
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

    i0 = next((i for i, v in enumerate(rev) if v), 0)   # 第一個有數字的年度（未取得的年度不寫成 0）
    take5 = f"營收 {Y[i0]} {fmt(rev[i0], 1)} → {Y7[-1]} {fmt(rev[len(Y7) - 1], 1)} {MU}"
    if om and i27 is not None and om[i27] is not None:
        take5 += f"；FY2027 營業利益率 {pct(om[i27], 1)}"
    if pe27:
        qe = re.search(r"(non-GAAP|Non-GAAP|非 GAAP|調整後)", lab(s, "PL", j_eps))
        take5 += f"；最新收盤是 FY2027 每股盈餘{'（' + qe.group(1) + '）' if qe else ''}的 {fmt(pe27, 1)} 倍" + (f"（每股盈餘乘以{pe_fx[1]} {fmt(pe_fx[0], 4)} 換成{c['un']}{pe_fx[2]}）" if pe_fx else "") + c.get("pe_note", "")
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
                y_.append(N("圖6", f"{nm} {y}", "PL", f"{cc}{j}") if isinstance(v, float) else None)
            sser.append({"name": short(nm, 16), "y": y_})
        # 設定 seg_skip_empty=True 時：開頭幾年所有分部都是空白（模型未收該年分部實績）就不畫那幾年，不把空白畫成 0。
        # 預設關閉：2026-12-21 試產全部 pai 頁，另有約 50 頁的開頭年度同樣是空白，一律打開會改到那些頁；其餘空白照舊以 0 計（堆疊圖本來就不畫 0）
        # 2026-12-25 起（重出的頁才生效）：開頭幾年分部有缺、加總對不上合併營收（差超過 1%）就不畫，不把未取得的分部畫成 0
        ok6 = [all(x["y"][i] is not None for x in sser) or (rev[i] and abs(sum(x["y"][i] or 0 for x in sser) / rev[i] - 1) <= 0.01) for i in range(len(Y7))]
        k0 = next((i for i in range(len(Y7)) if ok6[i]), 0)
        gap6 = [y for i, y in enumerate(Y7) if i >= k0 and rev[i] and abs(sum(x["y"][i] or 0 for x in sser) / rev[i] - 1) > 0.01]
        for x in sser:
            x["y"] = [0.0 if v is None else v for v in x["y"][k0:]]
        big = max(sser, key=lambda x: x["y"][len(Y7) - k0 - 1])
        c6 = card("c6", "圖 6", "營收由哪幾塊組成？", f"{Y7[-1]} 最大的一塊是「{esc(big['name'])}」{fmt(big['y'][-1], 1)} {MU}（占 {pct(big['y'][-1] / rev[len(Y7) - 1], 0)}）。" + (T(c["seg_note"]) if c.get("seg_note") else ""),
                  bar_chart(Y7[k0:], sser, MU, stacked=True, split=max(na - 1 - k0, 0)),
                  ("基準情境的分部營收（模型 PL 頁）。" if not k0 else f"基準情境的分部營收（模型 PL 頁）；{'、'.join(Y7[:k0])} 分部實績不完整，不畫。") + (f"分部加總與合併營收不同（{'、'.join(gap6)} 差超過 1%），差額是分部間沖銷或未列出的其他營收，合併營收以表 5 為準。" if gap6 else ""), f"PL 第 {segs[0][0]}–{segs[-1][0]} 列（情境 B）。")
    else:
        c6 = ""
    if len(SCS) < 3 and len(rev_alt) == 2:
        for sc, (sh, jj) in rev_alt.items():
            revS[sc] = [N("圖7", f"營收 情境 {sc} {y}", sh, f"{cc}{jj}") if isinstance(raw(sh, f"{cc}{jj}"), float) else 0.0 for cc, y in zip(COLS, Y)]
    c7 = "" if not ("A" in revS and "C" in revS) else card("c7", "圖 7", "三個情境的營收差多少？",
              f"{Y7[-1]} 營收：樂觀 {fmt(revS['A'][len(Y7) - 1], 1)}、基準 {fmt(rev[len(Y7) - 1], 1)}、保守 {fmt(revS['C'][len(Y7) - 1], 1)} {MU}。" + (T(c["scen_note"]) if c.get("scen_note") else ""),
              line_chart(Y7, [{"name": nm, "y": revS[sc][:len(Y7)], "color": col, "label_pts": [len(Y7) - 1]} for sc, nm, col in (("A", "樂觀", C[2]), ("B", "基準", C[0]), ("C", "保守", C[7]))], MU, split=max(na - 1, 0)),
              "三個情境的合併營收（模型 PL 頁各區塊）。", "PL（情境 A、B、C）。" if not rev_alt else "PL（情境 B）；" + "、".join(f"{sh}!{COLS[0]}{jj} 起（情境 {sc}）" for sc, (sh, jj) in sorted(rev_alt.items())) + "。")
    drv = T(c.get("drv", ""))
    if not (c6 or c7 or drv):
        drv = "模型 PL 頁沒有加總等於合併營收的分部營收，也沒有三個情境各自的營收列，本節不畫圖。"
    sec6 = sec("s6", "6　驅動因子（含營收推導）", drv) + c6 + c7

    # ── 8 對帳 ──
    rr8 = []
    H8 = {"m": "B", "cs": ["C"], "c2": {}, "n": "E"}   # 預設版式：項目｜模型｜對照｜差距｜說明
    HW = r"^(本模型|模型|情境 ?B|情境 ?A|年度|指引|參照|公司|共識|對照|差|說明|實績|市場|標記|來源)"
    for j in range(3, max(s.idx["Recon"]) + 1):
        a = lab(s, "Recon", j)
        if a and (a.startswith("反解") or re.match(r"^\d+[.．、]\s*反解", a)):
            break
        row = s.idx["Recon"].get(j, {})
        hs = {cc: str(v).strip() for cc, v in row.items() if cc in "BCDEFGH" and isinstance(v, str) and re.match(HW, str(v).strip())}
        if len(hs) >= 2:   # 表頭列：依欄名找模型、對照、說明欄
            g = lambda pat: next((cc for cc, h in sorted(hs.items()) if re.match(pat, h)), None)
            cs = [cc for pat in (r"^(指引低|指引下緣|參照低)", r"^(指引|參照|公司)", r"^共識(?!口徑)", r"^(對照|實績|市場)") for cc, h in sorted(hs.items()) if re.match(pat, h)]
            hi = g(r"^(指引高|指引上緣|參照高)")
            H8 = {"m": g(r"^(本模型|模型|情境 ?B)"), "cs": list(dict.fromkeys(cs)), "c2": {cc: hi for cc in cs if re.match(r"^(指引低|指引下緣|參照低)", hs[cc])} if hi else {}, "n": g(r"^說明")}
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
        isp8 = ("率" in a or "占" in a or "份額" in a or "年增" in a or "成長" in a) and (abs(b_) < 1.5 or abs(c_) < 1.5)   # 同一列兩欄同格式（模型年增 151%、對照 25% 時兩欄都用百分比）
        fz = lambda v: pct(v, 1) if isp8 else fmt(v, 2 if abs(v) < 100 else 0)
        rr8.append([esc(decode(a)), fz(b_), fz(c_) + (f"～{fz(c2)}" if c2 is not None and fz(c2) != fz(c_) else ""), esc(short(str(nt), 50, keep=True))])
    t8 = tcard("t8", "表 8", "模型和公司指引、市場共識對得上嗎？", T(c.get("recon_take", "模型（基準情境）與公司指引、資料商共識、賣方目標價的對照；公司與賣方是有立場的一方，只作對照。")),
               table(["項目", "模型（基準）", "公司、共識或對照", "說明"], rr8) if rr8 else "<p>—</p>", "對照值多數是公司指引或資料商、賣方的數字（Interested-party），取得日期見說明欄。", "Recon 頁。")
    sec8 = sec("s8", "8　對帳") + t8

    # ── 9 資料狀態 ──
    t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"{pxd} 收盤 {F(px)}（模型評等 {rate_m}，投資建議 {rec_m}）"], ["本頁用的現價", f"{px2d} 收盤 {F(s.px2)}（{spct(up)}，{rate_lbl}）"],
                                          ["收支關卡", esc(gate)], ["模型資料截止", f"{pxd}；之後股價 {spct(mv, 0)}，目標價仍是模型當時的計算"]],
                          "本頁的上檔與評等用最新收盤；目標價是模型用當時資料（含同業倍數）算的。", "", "Val；README。")
    inval = box("什麼情況會恢復評等或改變模型的結論（可觀察）" if su else f"什麼情況會推翻「{rate}」（可觀察）", [esc(inval_model.replace("失效條件（可觀察）：", "模型列的失效條件：")), T(c["watch"])])
    pend = box("之後要滾進模型的事項（本頁沒有改模型）", [f"<b>股價與同業倍數</b>：模型現價是 {pxd} 的 {F(px)}，之後股價 {spct(mv, 0)}；同業倍數也是當時的報價，要重建模型才會更新。"] + [T(x) for x in c.get("pend", [])], cls="pend")
    sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

    if os.environ.get("FACTS"):
        import json as _j
        rdm = [lab(s, "README", j) for j in sorted(s.idx["README"]) if lab(s, "README", j)]
        _j.dump(dict(folder=key, name=P, vars=V, notp=notp, gate=gate, model_rate=rate_m, model_rec=rec_m, readme=rdm,
                     top_sens=[(v["name"], v["lo"], v["hi"], "估值面" if v["val"] else "營運面") for k_, v in s.pairs[:10]],
                     flips=[(x["label"], x["tp"]) for x in flips][:10], flips_all=[(x["label"], x["key"], x["side"], "估值面" if x["val"] else "營運面", round(U(x["tp"]), 4), rating(U(x["tp"]))) for x in flips], reverse=rr, recon=rr8, segments=[x[1] for x in segs] if segs else None,
                     pl_rows=[[str(x) for x in r] for r in rows5], years=Y7), open(os.environ["FACTS"], "w"), ensure_ascii=False, indent=1)
    banner = (f"<p>{P} 最新收盤 {fmt(px_real, 2)} {c['un']}，模型上檔空間 <b>{spct(up)}</b>（台股不公開目標價；本頁價格以最新收盤＝100 的指數表示），{rate_lbl}。" if notp else f"<p>{P} 最新收盤 {F(s.px2)} {UN}，模型加權目標價 <b>{F(tp)} {UN}（{spct(up)}）</b>，{rate_lbl}。") + f"{T(c['lede'])}</p>"
    gate_auto = f"依上檔 {spct(up)} 是{vrate}，但收支關卡不通過（{gate_why}），評等為收支不足。" if GF else ""
    obs = [f"<b>評等：{rate}。</b>{gate_auto}{T(c['rate_note'])}",
           f"<b>為什麼{ {'強力買進': '看多', '買進': '看多', '中立': '中立', '放空': '看空', '強力放空': '看空', '收支不足': '不列買進', '暫停評等': '暫停評等'}[rate] }：</b>{T(c['why'])}",
           f"<b>證據：</b>{T(c['evid'])}",
           f"<b>風險：</b>{T(c['risk'])}",
           f"<b>最需要觀察：</b>{T(c['watch'])}"]
    tiles = [("最新收盤", fmt(px_real, 2) if notp else F(s.px2), c["un"] if notp else UN, px2d), ("加權目標價", F(tp), UN, f"上檔 {spct(up)}"), ] + ([("估值方法", "分部加總", "", "無單獨的兩法")] if (tp_dcf is None and tp_cmp is None) else [("現金流折現", F(tp_dcf), UN, sp(U(tp_dcf), 0)),
             (CMPN, F(tp_cmp), UN, sp(U(tp_cmp), 0))]) + [ ("三情境（樂觀／保守）", f"{F(tpS[0])}／{F(tpS[2])}", UN, "25%／50%／25% 加權"), (f"{pxd[5:]} 以來股價", spct(mv, 0), "", "模型現價日起")]
    foot = (f"資料：{os.path.basename(s.wb.rel)}（個股模型計算程式的輸出）；最新收盤取自 Yahoo Finance（{c.get('px_foot') or ('實體 AI 地圖每週換價檔' if DIR == 'physical_ai' else 'AI 軟體地圖每週換價，已寫入模型')}）。估值與模型數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。重點觀察與命題中的公司公告、新聞數字已標來源。"
            "本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果；「我們怎麼看」與重點觀察是研究判讀，市場怎麼想屬推論。")
    if su:   # 暫停評等的頁面沒有換價：不寫「最新收盤」與「之後股價 0%」
        banner = banner.replace("最新收盤 ", f"模型現價（{pxd}，不是最新股價）", 1)
        tiles = [(("模型加權值（只供參考）",) + x[1:] if x[0] == "加權目標價" else x) for x in tiles[:-1]] + [("目前評等", "暫停", "", "重建前不評等")]
    if bad:
        print("WARN checks not zero:", bad[:3])
    build(s, f"{c['title']}（{c['code']}）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec8 + sec9, foot, out_html, out_json, ver=page_ver(key), rec=False,
          navs=[("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s8", "8 對帳"), ("s9", "9 資料狀態")])
    if su:
        h = open(out_html, encoding="utf-8").read()
        h = h.replace(f"｜最新收盤 {px2d}｜", f"｜現價日 {pxd}｜").replace("最新收盤與模型現價相同，所需變動不變。", "")
        h = h.replace("<b>現價落在模型的算法之間。</b>", f"<b>{pxd} 的股價落在模型的算法之間。</b>").replace("現價相當於模型的哪一種算法？", f"{pxd} 的股價相當於模型的哪一種算法？")
        h = re.sub(r"；之後股價 [^，；]*?，目標價仍是模型當時的計算", "；之後股價大幅變動，還沒重算", h)
        h = re.sub(r"，之後股價 [^；]*?；同業倍數也是當時的報價", "，之後股價大幅變動；同業倍數也是當時的報價", h)
        h = h.replace("最新收盤取自 Yahoo Finance（實體 AI 地圖每週換價檔）", f"模型現價是 {pxd} 的收盤，沒有換價").replace("用的是模型現價，不是最新收盤。", "用的是模型現價，不是現在的股價。").replace("最新收盤", "模型現價")
        open(out_html, "w", encoding="utf-8").write(h)
        l_ = open(out_json, encoding="utf-8").read()
        open(out_json, "w", encoding="utf-8").write(l_.replace("最新收盤", "模型現價"))
    return dict(rate=rate, up=up, tp=tp, px=s.px2, segs=[x[1] for x in segs] if segs else None)


if __name__ == "__main__":
    print(make(sys.argv[1], sys.argv[2], sys.argv[3]))
