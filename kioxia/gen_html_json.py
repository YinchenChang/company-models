# v0.5（2026-11-05）：Kioxia 首次套用「個股 HTML 版面規格 v1.0」（docs/plan/個股HTML版面規格.md），同時 DCF 改標準版（FCFF＋WACC）。寫法比照 sndk/gen_html_json.py。
# 由 html_src.json（v0.4 的 html.json，內容不動）產生 kioxia/html.json；估值章 DCF 區塊與 Sens 目標價參數表由本檔依標籤重產。
# 用法：python3 kioxia/gen_html_json.py [成品 xlsx]（省略時取 kioxia/dist/ 內唯一的 xlsx）；勿手改 html.json。
import copy, glob, json, os, re, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "tools", "company_html"))
from relayout import relayout  # noqa: E402

X = sys.argv[1] if len(sys.argv) > 1 else (lambda f: f[0] if len(f) == 1 else sys.exit(f"dist 內應剛好一個 xlsx：{f}"))(glob.glob(os.path.join(HERE, "dist", "*.xlsx")))
OUT = os.path.join(HERE, "html.json")
SRC = json.load(open(os.path.join(HERE, "html_src.json"), encoding="utf-8"))
cfg = copy.deepcopy(SRC)
wb = openpyxl.load_workbook(X, data_only=True)


def find(sh, prefix, start=1, col=1):
    ws = wb[sh]
    for r in range(start, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").strip().startswith(prefix):
            return r
    raise KeyError((sh, prefix))


def sec(cid, c=None):
    return next(s for s in (c or cfg)["sections"] if s["id"] == cid)


def txt(ref):
    m = re.match(r"^@([^!]+)!([A-Z]+\d+)", str(ref))
    return str(wb[m.group(1)][m.group(2)].value or "") if m else str(ref or "")


V = lambda r, f="": f"@Val!B{r}" + (f"|{f}" if f else "")
VA = lambda r: f"@Val!A{r}"
INK = {str(wb["In"].cell(r, 1).value): r for r in range(4, wb["In"].max_row + 1) if wb["In"].cell(r, 1).value}
v_cmp0, v_up0 = find("Val", "Comparable 目標價（市場主流同業法）"), find("Val", "上檔空間：Comparable 目標價")

# ---- 前處理零（v0.5）：情境驅動表的 In 列號依「情境驅動對照」一節實際位置平移（v0.5 在其上方新增 M2 節，html_src 的列號已位移）----
def _shift_scn(blocks):
    for i_, b in enumerate(blocks):
        if b.get("type") == "table" and str(b.get("caption", "")).startswith("情境驅動"):
            old_h = int(re.search(r"In!B(\d+)", json.dumps(b["head"])).group(1))
            new_h = find("In", "情境驅動對照") + 1
            d = new_h - old_h
            if d:
                blocks[i_] = json.loads(re.sub(r"In!([A-Z]+)(\d+)", lambda m: f"In!{m.group(1)}{int(m.group(2)) + d}" if int(m.group(2)) >= old_h else m.group(0), json.dumps(b, ensure_ascii=False)))
            nb_ = len(blocks[i_]["rows"])
            assert wb["In"].cell(new_h + nb_, 1).value and not wb["In"].cell(new_h + nb_ + 1, 1).value, ("情境驅動表列數與 In 頁不符", new_h, nb_)
            # v0.5.3（第三輪修正第 15、39 項）：三情境欄依單位格式化（% 列顯示百分比，原為小數）
            for row_ in blocks[i_]["rows"]:
                r_ = int(re.search(r"In!B(\d+)", row_[0]).group(1)); u_ = str(wb["In"].cell(r_, 3).value or "")
                f_ = "p1" if u_ == "%" else ("n2" if u_ == "x" else "")
                if f_:
                    row_[1:4] = [x.split("|")[0] + "|" + f_ for x in row_[1:4]]
_shift_scn(sec("drivers")["blocks"])

# ---- 前處理一：驅動因子章的「單一參數」表其實是驅動 → 推導對照表（輸入、推導量、因果方向），移到附錄 ----
for b in sec("drivers")["blocks"]:
    if str(b.get("caption", "")).startswith("單一參數"):
        b["caption"] = "驅動 → 推導對照表（In 頁基準值與 PL 頁推導量）"

# ---- 前處理二：估值章（重點觀察與投資建議已在第一章與橫幅；kv 改為有標題的表；DCF 前加折現率表；同業表摺疊）----
def _dfmt(t):
    """DCF 頁明細列的顯示格式（v0.5.3）：只有稅率、折舊攤銷 ÷、資本支出 ÷、終值現值占 EV 用百分比；NOPAT、終值、每股價值不顯示成 %。"""
    if t.startswith(("稅率", "折舊攤銷 ÷", "資本支出 ÷", "終值現值占", "評價日後占")): return "p1"
    if t.startswith("折現因子"): return "n4"
    if t.startswith("隱含終值 EV／EBITDA"): return "x1"
    return "n2"


va = sec("valuation")
nb, old, i = [], va["blocks"], 0
while i < len(old):
    b = old[i]
    nxt = old[i + 1] if i + 1 < len(old) else {}
    if b["type"] == "h3" and b.get("text") == "重點觀察" and nxt.get("type") == "list":
        i += 2
        continue
    if b["type"] == "note" and b.get("parts", [""])[0] == VA(find("Val", "投資建議")):
        i += 1
        continue
    if b["type"] == "h3" and str(b.get("text", "")).startswith("相對倍數調整") and nxt.get("type") == "kv":
        nb.append({"type": "table", "caption": b["text"], "head": ["項目", "數值"], "rows": [list(x) for x in nxt["items"]]})
        i += 2
        continue
    if b["type"] == "kv":
        lab0 = txt(b["items"][0][0])
        if lab0.startswith("同業前瞻 P/B 中位數"):
            nb.append({"type": "table", "caption": "Comparable 目標價的計算（市場主流同業法：同業前瞻 P/B 中位數 × 前瞻每股淨值）", "head": ["項目", "數值"], "rows": [list(x) for x in b["items"]]})
        elif lab0.startswith("同業前瞻 P/E 中位數"):
            nb.append({"type": "table", "collapse": True, "summary": "展開：同業前瞻 P/E 法的對照值（並列參考，不進目標價）", "head": ["項目", "數值"], "rows": [list(x) for x in b["items"]]})
        else:
            raise SystemExit(f"估值章有未處理的 kv：{lab0}")
        i += 1
        continue
    if b["type"] == "table" and txt(b.get("caption", "")).startswith("0.1 DCF"):
        # v0.5：標準版 DCF。折現率（WACC 等）直接顯示、緊接 DCF 彙總之前；彙總與明細列號由標籤找
        h = find("Val", "0.1 DCF") + 1
        ke, ronic, pvx, dcf = find("Val", "股權成本 ke"), find("Val", "永續期 RONIC"), find("Val", "明確期 FCFF 現值"), find("Val", "DCF 目標價（情境加權）")
        nb.append({"type": "table", "caption": "DCF 折現率（標準版 DCF：WACC、股權成本、稅後債務成本、RONIC、永續成長率）", "head": ["項目", "數值", "說明"],
                   "rows": [[VA(r), V(r, "p2"), f"@Val!E{r}"] for r in range(ke, ronic + 1)]})
        pct = {str(find("Val", "其中：終值現值占 EV")): {c: "p1" for c in "BCD"}, str(find("Val", "隱含終值 EV／EBITDA")): {c: "x1" for c in "BCD"},
               str(find("Val", "評價用稀釋股數")): {c: "n3" for c in "BCD"}}
        nb.append({"type": "table", "caption": f"@Val!A{h - 1}", "head": [f"@Val!{c}{h}" for c in "ABCDE"],
                   "rowgen": {"sheet": "Val", "rows": f"{pvx}-{dcf}", "cols": list("ABCDE"), "fmts": ["", "n2", "n2", "n2", ""], "row_fmt": pct}})
        b0 = find("DCF", "情境 B（")
        b1 = find("DCF", "檢查：終值占 EV", start=b0)
        hd = find("DCF", "項目")
        lab = lambda r: str(wb["DCF"].cell(r, 1).value or "")
        nb.append({"type": "table", "collapse": True, "summary": "展開：情境 B 的無槓桿自由現金流明細（DCF 頁；情境 A、C 同式）", "caption": f"@DCF!A{b0}",
                   "head": [f"@DCF!{c}{hd}" for c in "ACDEFGH"],
                   "rowgen": {"sheet": "DCF", "rows": f"{b0 + 1}-{b1}", "cols": list("ACDEFGH"), "fmts": ["", "n2", "n2", "n2", "n2", "n2", "n2"],
                              "row_fmt": {str(r): {c: _dfmt(lab(r)) for c in "CDEFGH"} for r in range(b0 + 1, b1 + 1) if _dfmt(lab(r)) != "n2"}}})   # v0.5.3：只有比例列用百分比（第三輪修正第 38 項）
        i += 1
        continue
    if b["type"] == "bars":     # v0.5：舊 0.1 節的 DCF 目標價列已移位（Val 第 24 列 → 標籤所在列）
        b = copy.deepcopy(b)
        for it in b.get("items", []):
            if str(it.get("label", "")).startswith("@Val!A") and not txt(it["label"]):
                r_ = find("Val", "DCF 目標價（情境加權）")
                it["label"], it["value"] = VA(r_), V(r_)
    if b["type"] == "table" and txt(b.get("caption", "")).startswith("0.2 Comparable"):
        b = dict(b, collapse=True, summary="展開：記憶體同業的前瞻 P/B")
    nb.append(b)
    i += 1
va["blocks"] = nb

# ---- 前處理三：對帳表加標題（主要列用）；敏感度「目標價參數」表的列號改為 Sens 頁實際位置（舊設定的列號已位移）----
for b in sec("recon")["blocks"]:
    if b["type"] == "table" and not b.get("caption"):
        b["caption"] = "與公司實績、指引與共識的對照（共識只作對照，未用於校準）"
for b in sec("sens")["blocks"]:
    if b["type"] == "table" and str(b.get("caption", "")).startswith("@Sens!A"):
        t0 = find("Sens", "目標價參數")
        r1 = t0 + 2
        while wb["Sens"][f"A{r1 + 1}"].value and not str(wb["Sens"][f"A{r1 + 1}"].value).startswith(("核對", "檢查")):
            r1 += 1
        b["caption"] = f"@Sens!A{t0}"
        b["head"] = [f"@Sens!{c}{t0 + 1}" for c in "ABCDEFG"]
        b["rowgen"] = {"sheet": "Sens", "rows": f"{t0 + 2}-{r1}", "cols": list("ABCDEFG"), "fmts": ["", "", "n2", "sp1", "n2", "sp1", "n2"]}

# ---- 轉換：版面規格 v1.0 ----
scn_tok = re.split(r"[.\s]", str(wb["In"].cell(find("In", "情境驅動對照"), 1).value))[0]
B_NAND, B_COST, B_CO = "NAND 營收：市場層份額、價格、匯率與終端市場分部", "成本與營業費用", "全公司：股價、資產負債、股東回饋、折現率與目標價規則"
SPEC = {
 "in_skip": ["D", scn_tok],
 "in_groups": [
  [B_NAND, [
    ["校準：FY2026 第一季實績、第二季實績與市場層口徑", ["q1_rev", "q1_gp", "q1_op", "q1_ni", "q1_eps", "g2_rev", "g2_gp", "g2_op", "g2_ni", "kx_k"]],
    ["匯率", ["fx"]],
    ["終端市場分部占營收（FY2026–FY2029，假設）", ["sssh_26", "otsh_26", "sssh_27", "otsh_27", "sssh_28", "otsh_28", "sssh_29", "otsh_29"]],
    ["季度實績（FY2025）", [f"p{q}_{k}" for q in range(1, 5) for k in ("rev", "gp", "op", "ni")]],
    ["終端市場分部實績（FY2025、FY2026 第一季）", [f"p{q}_{k}" for q in range(1, 5) for k in ("ss", "sd")] + ["q1_ss", "q1_sd"]],
    ["FY2026 第三季公司指引（只作對帳）", ["g3_rev"]],
    ["Wattonomics 錨定係數（只用於敏感度）", ["wta_27", "wta_28", "wta_29"]]]],
  [B_COST, [
    ["每位元成本年降（情境）", ["cd_A", "cd_B", "cd_C"]],
    ["營業費用與業外", ["g2_ox", "ox_var", "ox_g", "nonop_q"]]]],
  [B_CO, [
    ["年度實績（FY2025）", ["a25_rev", "a25_ni", "a25_eps"]],
    ["股價與股數", ["px", "bb_px", "sh0", "dil"]],
    ["資產負債、資本支出與股東回饋", ["eq_j", "nc_j", "eq25", "da_y", "cap_2026", "cap_2027", "cap_2028", "cap_2029", "payout", "bb800", "bb800_sh"]],
    ["稅與淨現金收益率", ["tax", "ncy"]],
    ["折現率（標準版 DCF：股權成本、WACC、永續成長率、RONIC）", ["rf", "rf_us", "beta", "beta_u", "beta_u_med", "beta_du", "beta_de", "erp", "crp", "kd", "tax_w", "wacc_adj", "g_cap", "g_tv", "ronic_sp", "t_tgt", "dps_tgt"]],
    ["資本結構、淨現金與股數（評價用）", ["debt_v", "lease_v", "cash_v", "inv_v", "inv_k", "mi_v", "bs_date", "stub_frac", "stub_div", "sh_v"]],
    ["自由現金流（折舊、資本支出、營運資金的長期穩態）", ["fc_da", "fc_da_ss", "fc_cx", "fc_cx_ss", "fc_cx_d", "fc_wc"]],
    ["目標價規則與情境權重", ["tp_w_dcf", "tp_wA", "tp_wB", "tp_wC", "cons_tp"]],
    ["收斂期（FY2030 起回到循環中段）", ["tp_g", "nim10", "cyc_mA", "cyc_mB", "cyc_mC", "fade_mA", "fade_mB", "fade_mC", "fade_gA", "fade_gB", "fade_gC"]]]]],
 "blocks_to": {},
 "main": {
  "0.1 DCF": ["明確期 FCFF 現值", "終值現值", "企業價值 EV", "＋淨現金與投資", "＋Stub 期 FCFF", "淨現金滾到評價日", "DCF 情境價值推到 12 個月後", "DCF 目標價（情境加權）"],
  "DCF 折現率": ["股權成本", "稅後債務成本", "權益占資本", "WACC", "永續成長率", "永續期 RONIC"],
  "與公司實績、指引與共識": ["FY2026 上半營收 vs 公司指引", "FY2026 第三季營收", "FY2026 EPS vs 共識", "FY2027 EPS vs 共識", "FY2027 年底每股淨值 vs 共識"],
 },
}
if sec("drivers").get("intro"):
    SPEC["blocks_to"][sec("drivers")["intro"]] = B_NAND
cfg = relayout(cfg, X, SPEC)

# ---- 後處理一：橫幅中間格＝只看 Comparable（市場主流同業法；工作單補充規則 A）。本公司相對倍數調整係數為 1（資料不足），兩者同值，只改標籤 ----
v_rm, v_adj = find("Val", "相對倍數調整係數"), find("Val", "Comparable 目標價（相對倍數調整後）")
assert abs(wb["Val"][f"B{v_adj}"].value - wb["Val"][f"B{v_cmp0}"].value) < 1e-9, "Comparable 有相對倍數調整，橫幅附註需加調整後值"
cfg["hero"]["tiles"][1] = ["只看 Comparable 目標價（市場主流同業法）", V(v_cmp0, "n0"), ["上檔空間 ", V(v_up0, "sp1")]]
for t_ in cfg["hero"]["tiles"]:   # v0.5.3（第三輪修正第 17 項）：橫幅日圓金額取整數
    t_[1] = t_[1].split("|")[0] + "|n0"

# ---- 後處理二：龍捲風圖是「FY2028 EPS（情境 A）」的變動，不是加權目標價；標題改回正確口徑 ----
for b in sec("sens")["blocks"]:
    if b["type"] == "tornado":
        b["title"] = ("FY2028 EPS 相對基準的變動（情境 A；變動未達兩位數百分比的案例）" if b.get("collapse")
                      else "FY2028 EPS 相對基準的變動（情境 A；變動達兩位數百分比的案例；一次動一個輸入）")

# ---- 後處理三：驅動因子章的因果鏈說明（README 驅動因子各列）放在情境表之後；命題章補情境定義 ----
db = sec("drivers")["blocks"]
chain = next((b for b in db if b["type"] == "list" and any(str(x).startswith("@README!") for x in b.get("items", []))), None)
if chain:
    db.remove(chain)
    db.insert(1 if db and db[0]["type"] == "table" else 0, dict(chain))
intro = sec("drivers", SRC).get("intro")
nt = next((b for b in db if b["type"] == "note" and b.get("parts", [None])[0] == intro), None)
if nt:
    db.remove(nt)
    db.insert(0, nt)
old_kv = next(b for b in sec("thesis", SRC)["blocks"] if b["type"] == "kv")
sec("thesis")["blocks"] += [{"type": "h3", "text": "情境定義"}, copy.deepcopy(old_kv)]

# ---- 後處理四：附錄的版本要點（README 各版說明列；轉換器只找得到緊接的段落，本檔改為列出全部版本說明列）----
ws = wb["README"]
r_end = find("README", "展示層")
ver_rows = [[f"@README!A{r}"] for r in range(2, r_end) if re.match(r"^(v\d|\d{4}-\d{2}-\d{2}：)", str(ws.cell(r, 1).value or ""))]
st = sec("status")["blocks"]
st[:] = [b for b in st if not (b["type"] == "h3" and b.get("text") == "附錄：版本要點")]
st[:] = [b for b in st if not (b["type"] == "table" and str(b.get("summary", "")).startswith("展開：本版與前版"))]
ins = next(i for i, b in enumerate(st) if b["type"] == "h3" and "未找到" in str(b.get("text")))
st[ins:ins] = [{"type": "h3", "text": "附錄：版本要點"},
               {"type": "table", "collapse": True, "summary": "展開：各版的修改要點", "head": ["要點"], "rows": ver_rows}]

# ---- v0.5.5（2026-11-15）：三層協調 C4（tools/coord/coord.py：橫幅另一側讀數一格與揭露句、估值章開頭兩讀數表與長條圖）＋個股 HTML 版面規格 v1.3（kioxia/v13_html.py）----
sys.path.insert(0, os.path.join(HERE, "..", "tools", "coord"))
import coord as COORD  # noqa: E402
COORD.inject_html(cfg, X)
sys.path.insert(0, HERE)
import v13_html  # noqa: E402
v13_html.apply(cfg, wb, seg_note=dict(
    segs=["SSD 與儲存", "智慧裝置", "其他"],
    caption="堆疊＝情境 B（基準）的三個官方分部（SSD 與儲存、智慧裝置、其他），頂端數字＝情境 B 合併營收；虛線＝情境 A、情境 C 的合併營收。FY2026 起為情境推導（第一、二季為實績）；三情境的差異來自 NAND 價格路徑、加速器顆數與合資群份額。",
    is_caption="標準損益表（十億日圓；EPS 為日圓、稀釋、分割後）：FY2023A–FY2025A 實績（空白＝未找到）、FY2026E–FY2032E 情境 B（基準；GAAP）",
    drv_rows=["營收", "SSD 與儲存", "SSD 與儲存：AI 相關", "智慧裝置", "其他", "毛利率", "營業利益", "營業利益率", "淨利", "EPS", "每股淨值", "自由現金流"],
    drv_caption="分部營收推導（情境 B；十億日圓）：營收＝市場層 Kioxia 營收 × 公司口徑係數 × 匯率；SSD 與儲存、其他依占比，智慧裝置為差額；AI 相關為 SSD 與儲存的子列",
    drv_chart_caption="長條＝情境 B 的三個官方分部（會計年度）；折線＝毛利率與營業利益率（右軸）。營收隨市場層 NAND 價格與位元同向，成本以日圓計、隨每位元成本年降下降。",
    c0_caption="Kioxia 合併營收：公司財報實績（美元換算）vs 市場層（讀 Siliconomics）Kioxia CY2026 營收（主讀數、第二讀數；層級份額由本公司實績與指引反推而同源，標參考、不判定）"))

json.dump(cfg, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", OUT)
