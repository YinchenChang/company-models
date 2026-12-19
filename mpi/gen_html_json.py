# 旺矽 html.json 產生器（v0.2.2：DCF 彙總加 stub 期兩列、In 分組加第二輪修正新參數；v0.2：個股 HTML 版面規格 v1.0，docs/plan/個股HTML版面規格.md；DCF 為標準版（FCFF＋WACC），估值章放折現率、DCF 彙總與各情境 FCFF 明細）
# 讀 mpi/html_src.json（原版面設定，內容不動）→ 依列標籤重定位與整理 → relayout() → 寫 mpi/html.json（勿手改 html.json）。
# 用法：python3 mpi/gen_html_json.py [成品 xlsx]（省略時用 mpi/dist/ 內唯一的 xlsx）
# ───────── 以下為共通整理步驟（各公司 gen_html_json.py 相同；公司差異在檔尾 SPEC 與 CO 設定） ─────────
import copy, glob, json, os, re, sys
import openpyxl
from openpyxl.utils import get_column_letter
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools", "company_html"))
from relayout import relayout  # noqa: E402

X = sys.argv[1] if len(sys.argv) > 1 else (lambda fs: fs[0] if len(fs) == 1 else sys.exit(f"dist 內應剛好一個 xlsx：{fs}"))(sorted(glob.glob(os.path.join(HERE, "dist", "*.xlsx"))))
wb = openpyxl.load_workbook(X, data_only=True)
cfg = json.load(open(os.path.join(HERE, "html_src.json"), encoding="utf-8"))
sec = {s["id"]: s for s in cfg["sections"]}
IW = wb["In"]
INK = {str(IW.cell(r, 1).value): r for r in range(4, IW.max_row + 1) if IW.cell(r, 1).value}


def row(sh, label, start=1, exact=False, must=True):
    ws = wb[sh]
    for r in range(start, ws.max_row + 1):
        v = str(ws.cell(r, 1).value or "").strip()
        if (v == label.strip()) if exact else v.startswith(label.strip()):
            return r
    if must:
        raise KeyError((sh, label))
    return None


def until_blank(sh, r0):
    ws, r = wb[sh], r0
    while ws.cell(r, 1).value not in (None, ""):
        r += 1
    return r - 1


def text(spec):
    m = re.match(r"^@([^!]+)!([A-Z]+)(\d+)", spec) if isinstance(spec, str) else None
    return str(wb[m.group(1)][f"{m.group(2)}{m.group(3)}"].value or "") if m else str(spec or "")


def plain(t, fallback):
    """摘要文字：去節號與括號內容；仍含數字（年度除外）就用通用字樣（產生器禁止手寫數字）。"""
    c = re.sub(r"^[\d.\s]+", "", str(t or "")).strip()
    c = re.sub(r"（.*?）", "", c).strip()
    return c if c and not re.search(r"\d", re.sub(r"(FY|CY)\d{4}", "", c)) else fallback


V = lambda lab, c="B", f="": f"@Val!{c}{row('Val', lab)}" + (f"|{f}" if f else "")
VA = lambda lab: f"@Val!A{row('Val', lab)}"
SCN0 = row("In", "情境驅動對照")
SCN_TOKEN = re.split(r"[.\s]", str(IW.cell(SCN0, 1).value))[0]

# ── 驅動因子：「單一參數」對照表 → 附錄的驅動 → 推導對照表；情境驅動表依 In 頁現行列號重建 ──
for b in sec["drivers"]["blocks"]:
    cap = str(b.get("caption", ""))
    if cap.startswith("單一參數"):
        b["caption"] = "驅動 → 推導對照表"
    elif cap.startswith("情境驅動"):
        h = SCN0 + 1
        b["head"] = [f"@In!{c}{h}" for c in "BDEFCG"]
        b["rows"] = [[f"@In!B{r}", f"@In!D{r}|{f}", f"@In!E{r}|{f}", f"@In!F{r}|{f}", f"@In!C{r}", f"@In!G{r}|tag"]
                     for r in range(h + 1, until_blank("In", h + 1) + 1)
                     for f in [{"%": "p1", "x": "n2", "權重": "p0", "pt": "p1"}.get(str(IW.cell(r, 3).value), "n2")]]

# ── 估值：目標價與現價長條圖 → 結論主要項目 → DCF 折現率 → DCF → Comparable → 相對倍數調整；舊法與規則值集中摺疊 ──
VW = wb["Val"]
_hdr = []
for r in range(1, VW.max_row + 1):
    a = VW.cell(r, 1).value
    m = re.match(r"^(\d+(?:\.\d+)?)[\s.]", a) if isinstance(a, str) else None
    if m and all(VW.cell(r, c).value in (None, "") for c in range(2, 6)):
        _hdr.append((r, m.group(1)))


def val_kind(r):
    k = None
    for hr, num in _hdr:
        if hr <= r:
            k = num
    return "tp" if k is not None and k.split(".")[0] == "0" else "ref"


def val_rows(b):
    rs = [int(x) for x in re.findall(r"@Val!(?:[A-Z]+)(\d+)", json.dumps({k: v for k, v in b.items() if k not in ("caption",)}, ensure_ascii=False))]
    g = b.get("rowgen")
    if g and g.get("sheet") == "Val":
        rs.append(int(str(g["rows"]).split("-")[0].split(",")[0]))
    return min(rs) if rs else None


def pfmt(lab):
    v = VW.cell(row("Val", lab), 2).value
    return "n0" if isinstance(v, (int, float)) and abs(v) >= 1000 else "n2"


DROP_ROWS = {row("Val", p, must=False) for p in ("上檔空間級距", "投資建議", "目標價方法")} - {None}
CONC = [("目標價（DCF 與 Comparable 加權）", "px"), ("DCF 目標價（情境加權）", "px"), ("Comparable 目標價（相對倍數調整後）", "px"),
        ("Comparable 目標價（市場主流同業法）", "px"), ("現價（", "px"), ("上檔空間：加權目標價", "sp1"), ("上檔空間：Comparable 目標價", "sp1"),
        ("上檔空間級距", ""), ("投資建議", ""), ("市場共識目標價", "px"), ("與市場共識目標價的差距：EPS 因素", "sp1"),
        ("與市場共識目標價的差距：倍數因素", "sp1"), ("價格帶", ""), ("目標價方法", "")]
conc = {"type": "table", "caption": "目標價、現價與投資建議", "head": ["項目", "數值"],
        "rows": [[VA(l), V(l, f=pfmt(l) if f == "px" else f)] for l, f in CONC if row("Val", l, must=False)]}
hr_ = row("Val", "歷史倍數檢查", must=False)
hist = [{"type": "table", "collapse": True, "summary": "展開：歷史倍數檢查（現價隱含市盈率的十年分位；只作檢查）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
         "rows": [[f"@Val!A{hr_}", f"@Val!B{hr_}|p0", f"@Val!C{hr_}|p0", f"@Val!D{hr_}|p0"]]}] if hr_ else []
bars = {"type": "bars", "title": "目標價與現價", "fmt": pfmt("目標價（DCF 與 Comparable 加權）"), "items": [
    {"label": VA(l), "value": V(l), "series": s} for l, s in (("DCF 目標價（情境加權）", 0), ("Comparable 目標價（相對倍數調整後）", 1),
                                                         ("目標價（DCF 與 Comparable 加權）", 2), ("市場共識目標價", 0)) if row("Val", l, must=False)],
    "ref": {"label": VA("現價（"), "value": V("現價（")}}
def dcf_blocks():
    """標準版 DCF：折現率表（緊接 DCF 彙總之前）、DCF 彙總、各情境 FCFF 明細（摺疊）、口徑說明。列號依標籤定位。"""
    vr = lambda lab: row("Val", lab)
    rate_t = {"type": "table", "caption": "DCF 折現率：WACC、股權成本、稅後債務成本、RONIC、永續成長率", "head": ["項目", "數值", "說明"],
              "rows": [[f"@Val!A{vr(l)}", f"@Val!B{vr(l)}|{f}", f"@Val!E{vr(l)}"] for l, f in
                       (("股權成本 ke", "p2"), ("稅後債務成本", "p2"), ("權益占資本", "p1"), ("WACC", "p2"), ("永續成長率 g", "p2"), ("永續期 RONIC", "p2"))]}
    h = vr("股權成本 ke") - 1
    px = pfmt("DCF 目標價（情境加權）") if "pfmt" in globals() else "n2"
    summ = [("明確期 FCFF 現值", "n1"), ("終值現值", "n1"), ("企業價值 EV", "n1"), ("＋淨現金與投資", "n1"), ("＋Stub 期 FCFF", "n1"), ("淨現金滾到評價日", "n1"), ("評價用稀釋股數", "n3"), ("DCF 情境每股價值（評價日）", px),
            ("DCF 情境價值推到 12 個月後", px), ("其中：終值現值占 EV", "p1"), ("隱含終值 EV／EBITDA", "x1")]
    sum_t = {"type": "table", "caption": "DCF 彙總：明確期現值、終值現值、企業價值、淨現金與每股價值", "head": [f"@Val!{c}{h}" for c in "ABCD"],
             "rows": [[f"@Val!A{vr(l)}"] + [f"@Val!{c}{vr(l)}|{f}" for c in "BCD"] for l, f in summ] + [[f"@Val!A{vr('DCF 目標價（情境加權）')}", f"@Val!B{vr('DCF 目標價（情境加權）')}|{px}", "", ""]]}
    D = wb["DCF"]
    hd = next(r for r in range(1, 12) if D.cell(r, 1).value == "項目")
    cols = [get_column_letter(c) for c in range(3, D.max_column + 1) if D.cell(hd, c).value]
    out = [rate_t, sum_t]
    for r in range(1, D.max_row + 1):
        if D.cell(r, 1).value == "營收" and str(D.cell(r - 1, 1).value or "").startswith("情境"):
            pv = next(k for k in range(r, r + 20) if str(D.cell(k, 1).value or "").startswith("現值（FCFF"))
            rf = {str(k): {c: ("p1" if str(D.cell(k, 1).value).startswith(("稅率", "折舊攤銷 ÷", "資本支出 ÷")) else "n3") for c in cols}
                  for k in range(r, pv + 1) if str(D.cell(k, 1).value).startswith(("稅率", "折舊攤銷 ÷", "資本支出 ÷", "折現因子"))}
            out.append({"type": "table", "caption": f"@DCF!A{r - 1}", "collapse": True, "summary": "展開：本情境各年無槓桿自由現金流明細",
                        "head": [f"@DCF!A{hd}"] + [f"@DCF!{c}{hd}" for c in cols],
                        "rowgen": {"sheet": "DCF", "rows": f"{r}-{pv}", "cols": ["A"] + cols, "fmts": [""] + ["n1"] * len(cols), "row_fmt": rf}})
    out.append({"type": "note", "parts": ["@DCF!A2"]})
    return out


tp_b, ref_b, rel_tbl, pend, rate_done = [], [], None, None, False
for b in sec["valuation"]["blocks"]:
    t = b["type"]
    if t == "bars" or (t == "h3" and b.get("text") == "重點觀察") or (t == "list" and str(b.get("items", [""])[0]).startswith("@README!")):
        continue
    if t == "h3":
        pend = b["text"]
        continue
    rr = val_rows(b)
    if t == "kv":
        if pend and pend.startswith("相對倍數調整"):
            rel_tbl = {"type": "table", "caption": pend, "head": ["項目", "數值"], "rows": [[k, v] for k, v in b["items"]]}
            pend = None
            continue
        b = {"type": "table", "caption": pend or "", "head": ["項目", "數值"], "rows": [list(it) for it in b["items"]]}
        if not b["caption"]:
            b.pop("caption")
    if t == "note" and rr in DROP_ROWS:
        continue
    if t == "table" and rr is not None and val_kind(rr) == "tp" and (text(b.get("caption", "")).startswith("0.3") or b.get("caption") == "目標價（DCF 與 Comparable 加權）"):
        continue   # 原結論表：由上方 conc 取代
    kind = val_kind(rr) if rr else ("tp" if not ref_b else "ref")
    if kind == "tp":
        if b["type"] == "table" and text(b.get("caption", "")).startswith("0.1") and not rate_done:
            tp_b.extend(dcf_blocks())   # 舊 0.1 DCF（股東現金流）表：改為標準版 DCF 的折現率、彙總與明細
            rate_done = True
            pend = None
            continue
        if pend:
            tp_b.append({"type": "h3", "text": pend})
        tp_b.append(b)
    else:
        if b["type"] == "table" and not b.get("collapse"):
            first = b["rows"][0][0] if b.get("rows") and isinstance(b["rows"][0], list) else ""
            sect = [hr for hr, _ in _hdr if rr and hr <= rr]
            fb = plain(VW.cell(sect[-1], 1).value, "") if sect else ""
            b = dict(b, collapse=True, summary="展開：" + plain(pend or text(b.get("caption", "")), fb or (plain(text(first), "參考") + "等項目")))
        elif pend:
            ref_b.append({"type": "h3", "text": pend})
        ref_b.append(b)
    pend = None
if not rate_done:
    tp_b[0:0] = dcf_blocks()
# 敏感度：目標價參數表（標準版 DCF 案例）依 Sens 頁現行列號重建
for b in sec["sens"]["blocks"]:
    if b["type"] == "table" and text(b.get("caption", "")).startswith("目標價參數"):
        r0 = row("Sens", "目標價參數")
        b["caption"] = f"@Sens!A{r0}"
        b["head"] = [f"@Sens!{c}{r0 + 1}" for c in "ABCDEFG"]
        _pf = pfmt("目標價（DCF 與 Comparable 加權）") if "pfmt" in globals() else "n2"
        b["rowgen"] = {"sheet": "Sens", "rows": f"{r0 + 2}-{row('Sens', '檢查：閉式公式', r0) - 1}", "cols": ["A", "B", "C", "D", "E", "F", "G"], "fmts": ["", "", _pf, "sp1", _pf, "sp1", _pf]}
sec["valuation"]["blocks"] = [bars, conc] + hist + tp_b + ([rel_tbl] if rel_tbl else []) + \
    ([{"type": "h3", "text": "參考：舊法、規則值與市場隱含倍數（不進目標價）"}] + ref_b if ref_b else [])
_rv = row("README", "估值：", must=False)
if _rv:
    sec["valuation"]["intro"] = f"@README!A{_rv}"   # Val!A1 偏重舊法（規則值），改用 README 的目標價方法說明
sec["thesis"].pop("intro", None)   # 與頂層核心問題重複
old_thesis_kv = copy.deepcopy(next((b for b in sec["thesis"]["blocks"] if b["type"] == "kv"), None))


def post(cfg):
    # 1. 橫幅第二格（補充規則 A）：只看 Comparable 目標價（市場主流同業法，未經相對倍數調整）與其上檔空間；
    #    有相對倍數調整時，進加權的調整後值寫在橫幅附註（上檔空間取 README 頁 HTML 橫幅附註用列）
    cfg["hero"]["tiles"][1] = ["只看 Comparable 目標價（市場主流同業法）", V("Comparable 目標價（市場主流同業法）", f="n2"),
                               ["上檔空間 ", V("上檔空間：Comparable 目標價", f="sp1")]]
    hb = row("README", "HTML 橫幅附註用：", must=False)
    if hb and row("Val", "Comparable 目標價（相對倍數調整後）", must=False):
        cfg["hero"]["note"] = cfg["hero"]["note"] + ["；進加權的 Comparable 為相對倍數調整後 ", V("Comparable 目標價（相對倍數調整後）", f="n2"),
                                                     "（上檔空間 ", f"@README!B{hb}|sp1", "）"]
    # 2. 敏感度龍捲風圖：標題依 Sens 頁欄名（本模型龍捲風不是加權目標價）
    for b in sec["sens"]["blocks"]:
        if b["type"] == "tornado":
            b["title"] = [f"@Sens!{b['value_col']}3", "，一次動一個輸入（", "@Sens!A4", "）",
                          "：變動未達兩位數百分比的案例" if b.get("collapse") else "：變動達兩位數百分比的案例"]
    # 3. In 頁單位「pt」（比例差）與「NT$」（每股金額）顯示格式：轉換器預設一位小數，改為百分比與兩位小數
    for b in sec["drivers"]["blocks"]:
        for r in b.get("rows", []):
            if isinstance(r, list) and isinstance(r[0], str) and r[0].startswith("@In!B"):
                u = str(IW.cell(int(r[0][5:]), 3).value)
                to = {"pt": "|p1", "NT$": "|n2"}.get(u)
                if to:
                    r[1:4] = [c.replace("|n1", to) if isinstance(c, str) else c for c in r[1:4]]
    # 4. 第一章補情境定義與口徑（原第一章的對照表）
    if old_thesis_kv:
        sec["thesis"]["blocks"] += [{"type": "h3", "text": "情境定義與口徑"}, old_thesis_kv]
    json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print("ok", os.path.relpath(X, HERE))

# ───────── 旺矽：敏感度（主表與龍捲風依 Sens 頁現行列號；目標價參數另表）──────────
_c0, _c1 = 5, row("Sens", "情境 B 全權重") - 1
_tp0 = row("Sens", "目標價參數")
for b in sec["sens"]["blocks"]:
    if b["type"] == "tornado":
        b["rows"] = f"{_c0}-{_c1}"
    if b["type"] == "table" and b.get("rowgen", {}).get("sheet") == "Sens":
        b["rowgen"]["rows"] = f"4-{row('Sens', '情境 C 全權重')}"
    if b["type"] == "note" and b["parts"] == ["@Sens!A34"]:
        b["parts"] = [f"@Sens!A{row('Sens', '讀法：')}"]
_ix = next(i for i, b in enumerate(sec["sens"]["blocks"]) if b["type"] == "table")
sec["sens"]["blocks"].insert(_ix + 1, {"type": "table", "caption": f"@Sens!A{_tp0}", "head": [f"@Sens!{c}{_tp0 + 1}" for c in "ABCDEFG"],
                                        "rowgen": {"sheet": "Sens", "rows": f"{_tp0 + 2}-{row('Sens', '檢查：閉式公式', _tp0) - 1}", "cols": list("ABCDEFG"), "fmts": ["", "", "n0", "sp1", "n0", "sp1", "n0"]}})
for b in sec["recon"]["blocks"]:
    if b["type"] == "table" and "rowgen" in b and not b.get("caption"):
        b["caption"] = "本模型與公司指引、券商預估、Siliconomics 市場與產能的對照"
AI = "AI／HPC 探針卡（垂直與 MEMS 探針卡）"
SPEC = {
 "in_skip": ["鍵", SCN_TOKEN],
 "in_groups": [
  [AI, [
    ["AI 加速器顆數與情境係數（讀 Siliconomics）", ["units_26", "units_27", "units_28", "units_29", "um28_A", "um29_A", "um28_B", "um29_B", "um28_C", "um29_C"]],
    ["每顆測試時間係數與旺矽曝險", ["nvtt_26", "astt_26", "nvtt_27", "astt_27", "nvtt_28", "astt_28", "nvtt_29", "astt_29", "ex_nv"]],
    ["AI 占探針卡、份額與價格、每顆內容", ["ai_sh25", "ai_sh26", "rel27_A", "rel28_A", "rel29_A", "rel27_B", "rel28_B", "rel29_B", "rel27_C", "rel28_C", "rel29_C", "g_ct"]]]],
  ["其他探針卡（懸臂 CPC 等）", [
    ["非 AI SoC 成長與超額成長", ["g_nonai", "d_npc"]]]],
  ["設備（AST、溫控、光電／CPO 測試）", [
    ["CPO 測試設備與滲透率（讀 Siliconomics）", ["k_cpo", "cpo_A_26", "cpo_A_27", "cpo_A_28", "cpo_A_29", "cpo_B_27", "cpo_B_28", "cpo_B_29", "cpo_C_27", "cpo_C_28", "cpo_C_29"]],
    ["SEMI 測試設備路徑與設備情境係數", ["semi_27", "semi_28", "semi_29", "eqk28_A", "eqk29_A", "eqk28_B", "eqk29_B", "eqk28_C", "eqk29_C"]]]],
  ["全公司：錨點、損益、股價、折現率與目標價規則", [
    ["FY2026 錨點（第三季營收實績與第四季指引）", ["q3_pcsh", "q3_oth", "q3_gm", "q4_gm", "q4_g", "q4_pcsh", "q_opx", "q_nioi"]],
    ["毛利率、營業費用、淨利與股數（FY2027 起）", ["gm27_A", "gmL_A", "gm27_B", "gmL_B", "gm27_C", "gmL_C", "gm_adj", "phi", "ni_oi", "sh_g", "g_oth"]],
    ["股價、市場倍數與券商預估", ["px", "pe_ttm", "fpe", "cons_feps", "cons_tp", "cons_eps26", "cons_eps27", "al_eps27", "al_eps28", "cons_rev26"]],
    ["目標價規則", ["tp_wA", "tp_wB", "tp_wC", "tp_w_dcf"]],
    ["延伸期收斂法（FY2030–FY2032）", ["tp_g", "fade_gA", "fade_gB", "fade_gC", "fade_mA", "fade_mB", "fade_mC"]],
    ["折現率（標準版 DCF：股權成本、WACC、永續成長率、RONIC）", ["rf", "rf_us", "beta_u", "beta_du", "beta_de", "beta", "erp", "crp", "kd", "tax_w", "wacc_adj", "g_cap", "g_tv", "ronic_sp", "t_tgt", "dps_tgt"]],
    ["資本結構、淨現金與股數（評價用）", ["debt_v", "lease_v", "cash_v", "inv_v", "inv_k", "mi_v", "bs_date", "stub_frac", "stub_div", "sh_v"]],
    ["自由現金流（折舊、資本支出、營運資金）", ["fc_da", "fc_da_ss", "fc_cx", "fc_cx_ss", "fc_cx_d", "fc_wc"]],
    ["Wattonomics 錨定係數（只進敏感度）", ["wta_27", "wta_28", "wta_29"]]]]],
 "blocks_to": {},
 "main": {"目標價、現價與投資建議": ["目標價（DCF 與 Comparable 加權）", "DCF 目標價（情境加權）", "Comparable 目標價（市場主流同業法）", "現價（", "上檔空間：加權目標價", "投資建議", "市場共識目標價"],
          "DCF 彙總": ["明確期 FCFF 現值", "終值現值", "企業價值 EV", "＋淨現金與投資", "＋Stub 期 FCFF", "淨現金滾到評價日", "DCF 情境價值推到 12 個月後", "DCF 目標價（情境加權）"],
          "DCF 折現率": ["股權成本", "稅後債務成本", "權益占資本", "WACC", "永續成長率", "永續期 RONIC"],
          "相對倍數調整": ["同業 10 年中位數的中位數", "相對倍數調整係數", "Comparable 目標價（相對倍數調整後）"],
          "本模型與公司指引": ["FY2026 EPS vs 法人", "FY2027 EPS vs 法人", "FY2028 EPS vs ALETHEIA", "FY2027 AI 探針卡 ÷ FY2026"]},
}
cfg = relayout(cfg, X, SPEC)
post(cfg)
# 補充規則 A：本模型相對倍數調整係數為 1（調整前後同值），橫幅只改標籤、不加「進加權的 Comparable」附註
_adj = row("Val", "Comparable 目標價（相對倍數調整後）", must=False)
if _adj and abs((wb["Val"][f"B{_adj}"].value or 0) - (wb["Val"][f"B{row('Val', 'Comparable 目標價（市場主流同業法）')}"].value or 0)) < 1e-9:
    _p = os.path.join(HERE, "html.json")
    _c = json.load(open(_p, encoding="utf-8"))
    _n = _c["hero"]["note"]
    if "；進加權的 Comparable 為相對倍數調整後 " in _n:
        _c["hero"]["note"] = _n[:_n.index("；進加權的 Comparable 為相對倍數調整後 ")]
    json.dump(_c, open(_p, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
# ───────── v0.2.5（2026-11-15）：個股 HTML 版面規格 v1.3＋三層協調（兩讀數、C0（實績））；共通步驟 mpi/html13.py（與電源散熱四家同一份；樣板 NVIDIA、Advantest、泰瑞達、京元電） ─────────
import html13  # noqa: E402
cfg = json.load(open(os.path.join(HERE, "html.json"), encoding="utf-8"))   # 取補充規則 A 處理後的設定
_AI = "AI／HPC 探針卡（VPC、MEMS；命題子列）"
H = {
    "ver": "v0.2.10",
    "units_chart": lambda pB, hB: {
        "type": "theme", "title": "AI／HPC 探針卡、其他探針卡、設備與其他營收（情境 B，十億元）與 AI／HPC 探針卡占營收（右軸）", "x": f"@PL!D{hB}:G{hB}",
        "fmt": "n1", "fmt_r": "p0", "stack": True, "pad": 1.25, "total": f"@PL!D{pB('營收')}:G{pB('營收')}",
        "bars": [{"name": ["AI／HPC 探針卡（垂直、MEMS）"], "y": f"@PL!D{pB(_AI)}:G{pB(_AI)}", "color": "#0b7a80"},
                 {"name": ["其他探針卡（懸臂等）"], "y": f"@PL!D{pB('其他探針卡（CPC 等）')}:G{pB('其他探針卡（CPC 等）')}", "color": "#6fc7cb"},
                 {"name": ["設備（AST、溫控、光電與 CPO 測試）"], "y": f"@PL!D{pB('設備')}:G{pB('設備')}", "color": "#c29a2b"},
                 {"name": ["其他"], "y": f"@PL!D{pB('其他')}:G{pB('其他')}", "color": "#b9b4a6"}],
        "lines": [{"name": ["AI／HPC 探針卡占營收"], "y": f"@PL!D{pB('AI／HPC 探針卡 ÷ 營收')}:G{pB('AI／HPC 探針卡 ÷ 營收')}", "axis": "r", "color": "#3b3838", "labels": True}],
        "caption": "堆疊＝四塊營收，頂端數字＝營收；折線＝AI／HPC 探針卡占營收（右軸）。回答命題：AI 加速器晶圓測試量帶動高階探針卡，旺矽份額與每顆內容能否守住決定成長；FY2026 為校準年（AI 占比為假設）。"},
    "sc_caption": "三情境 FY2027 起差在份額與價格相對值、毛利率與設備情境係數，顆數係數的差異自 CY2028 起；FY2030 起為延伸期（收斂法）。",
    "seg": [("一、AI 加速器 → 晶圓測試量", "A. AI 加速器", "B. 營收分部"), ("二、營收分部", "B. 營收分部", "C. 毛利與損益"), ("三、毛利與損益", "C. 毛利與損益", "情境 C")],
    "seg_caption": "分部營收推導（情境 B；十億元新台幣）：AI／HPC 探針卡＝FY2026 × 晶圓測試量指數 × 份額與價格相對值 × 內容指數；加其他探針卡、設備與其他得營收",
    "gw_chart": lambda pB, hB: {
        "type": "theme", "title": "AI 加速器顆數（百萬顆，長條）與晶圓測試量指數（右軸）：情境 B", "x": f"@PL!D{hB}:G{hB}",
        "fmt": "n1", "fmt_r": "n2", "stack": False, "pad": 1.3,
        "bars": [{"name": ["AI 加速器顆數（含情境係數）"], "y": f"@PL!D{pB('AI 加速器顆數（含情境係數）')}:G{pB('AI 加速器顆數（含情境係數）')}", "color": "#0b7a80"}],
        "lines": [{"name": ["晶圓測試量指數（以 FY2026 為基期）"], "y": f"@PL!D{pB('晶圓測試量指數（2026＝1）')}:G{pB('晶圓測試量指數（2026＝1）')}", "axis": "r", "color": "#c29a2b", "labels": True}],
        "caption": "AI 探針卡的產業輸入：加速器顆數（讀 Siliconomics 基準，情境 B 顆數係數）× 每顆測試時間 × 旺矽曝險＝晶圓測試量指數；乘份額與價格相對值、每顆內容即 AI／HPC 探針卡營收。"},
    "recon_h3": "公司指引、券商預估與 Siliconomics 的對照（原有）",
    "plain": {f"Val!E{row('Val', 'WACC', exact=True)}": "股權成本與稅後債務成本以市值權重加權；WACC 調整只用於敏感度（基準為零）",
              f"Val!A{row('Val', '永續成長率 g')}": "永續成長率 g（長期成長上限與無風險利率取小者）",
              f"Val!A{row('Val', '永續期 RONIC')}": "永續期 RONIC（＝WACC＋超額報酬差）",
              f"Val!A{row('Val', 'DCF 情境價值推到 12 個月後')}": "DCF 情境價值推到目標時點（以股權成本複利，扣除期間股利）",
              f"In!B{INK['g_tv']}": "永續成長率 g（最後一年之後；長期成長上限與無風險利率取小者）",
              f"In!B{INK['scn_fade_g']}": "FY2032 營收年增收斂目標（A 為基準加兩個百分點、B 為基準、C 為基準減兩個百分點）",
              f"README!A{row('README', '預估期間：')}": "預估期間：FY2027–FY2029 由驅動因子推導；FY2030 起為收斂法，非驅動因子推導（營收年增與淨利率由 FY2029 線性收斂到長期目標，FY2032 達到；PL 頁灰底）。",
              f"Units!A{row('Units', '讀法：AI／HPC 探針卡')}": "讀法：AI／HPC 探針卡 FY2026 以 AI 占探針卡比例（Assumed）校準，不是公司揭露數字；晶圓測試量用 Siliconomics 的每顆測試時間係數加權，NVIDIA 部分再乘旺矽曝險。份額與價格相對值是 Assumed，只有相對變化影響 FY2027 起的營收。"},
    "fold": {"DCF!A2": "展開：DCF 的營業利益與自由現金流口徑", f"Units!A{row('Units', '讀法：AI／HPC 探針卡')}": "展開：AI／HPC 探針卡的校準與晶圓測試量讀法"},
    "ext": lambda row_: (3, {k: (row_("PL", "營收", row_("PL", f"情境 {k}", 1, True), True), row_("PL", "EPS", row_("PL", f"情境 {k}", 1, True), True)) for k in "ABC"}),
}
html13.apply(cfg, wb, X, H, os.path.join(HERE, ".."))
json.dump(cfg, open(os.path.join(HERE, "html.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("v1.3 ok", os.path.relpath(X, HERE))
