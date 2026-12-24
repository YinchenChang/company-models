# 由 build_spotify.py 的列號對照（ROWMAP）產生 software_ai/spotify/html.json（版面規格 v1.3；列號隨模型變動，勿手改 html.json）。
# 用法：python3 software_ai/spotify/gen_html_json.py <成品 xlsx> <rowmap.json> software_ai/spotify/html.json
import json, sys
import openpyxl

X, RM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
rm = json.load(open(RM, encoding="utf-8"))
wb = openpyxl.load_workbook(X, data_only=True)
PR, IX, RID, VR, RVR, RCR, DR, INR = rm["PR"], rm["IX"], rm["RID"], rm["VR"], rm["RVR"], rm["RCR"], rm["DR"], rm["IN"]
HR, STDH = rm["HR"], rm["STDH"]
PB = PR["B"]
C = list("CDEFGHIJKL")


def rng(sh, r, c1="F", c2="L"):
    return f"@{sh}!{c1}{r}:{c2}{r}"


def vv(k, col="B", f=""):
    return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")


SE = wb["Sens"]
case_rows = [r for r in rm["SE_ROWS"] if isinstance(SE.cell(r, 5).value, (int, float))]
sens_blocks = []
for side in ("低", "高"):
    rs = [r for r in case_rows if SE.cell(r, 3).value == side]
    big = [r for r in rs if abs(SE.cell(r, 5).value) >= 0.1]
    small = [r for r in rs if 0.0005 <= abs(SE.cell(r, 5).value) < 0.1]
    base = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "E", "fmt": "sp1"}
    pick = sorted(big or rs, key=lambda r: -abs(SE.cell(r, 5).value))[:1] if not big else sorted(big, key=lambda r: -abs(SE.cell(r, 5).value))
    sens_blocks.append(dict(base, title=f"加權目標價相對基準：輸入取{side}值，變動達兩位數百分比的案例", rows=",".join(map(str, pick))))
    if small:
        sens_blocks.append(dict(base, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, sorted(small, key=lambda r: -abs(SE.cell(r, 5).value)))), collapse=True,
                                summary=f"展開：輸入取{side}值，變動未達兩位數百分比的案例"))
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（含收支關卡 B、DCF 目標價與投資建議）",
                    "head": ["驅動", "設定", "方向", "加權目標價", "相對基準", "收支關卡 B", "DCF 目標價", "投資建議"],
                    "rowgen": {"sheet": "Sens", "rows": f"4-{rm['SE_END']}", "cols": ["A", "B", "C", "D", "E", "H", "I", "J"], "fmts": ["", "", "", "n0", "sp1", "n1", "n0", ""]}})
sens_blocks.append({"type": "kv", "items": [[f"@Sens!A{rm['SE_BASE']}", f"@Sens!D{rm['SE_BASE']}|n0"], ["模型狀態", f"@Sens!D{rm['SE_STATUS']}"], ["build_id", f"@Sens!D{rm['SE_BID']}"]]})


def met(name, key, fmt, chart=False):
    m = {"name": name, "fmt": fmt, "rows": {s: rng("PL", PR[s][key], "G", "L") for s in "ABC"}}
    if chart: m["chart"] = True
    return m


std_keys = ["rev", "yoy", "cogs", "gp", "gm", "opx", "oi", "opm", "oth", "pti", "tax", "ni", "nia", "nm", "eps"]


def row_std(k):
    r = IX[k]
    f = "p1" if k in ("yoy", "gm", "opm", "nm") else ("n2" if k == "eps" else "n1")
    return [f"@PL!A{r}"] + [f"@PL!{c}{r}|{f}" for c in C]


head_std = [f"@PL!A{STDH}"] + [f"@PL!{c}{STDH}" for c in C]
cfg = {
    "company": "Spotify", "ticker": "SPOT", "layout": "v1.3", "wide_text": True,
    "thesis": "@README!A3",
    "question": "Premium 訂閱數與漲價能否續增、毛利率能否擴張（AI 音樂供給讓版稅占比下降，或稀釋平台內容與使用時間）",
    "scenarios": [{"key": "A", "name": "情境 A（廣告 ARPU 回升、無侵蝕、版稅占比下降最快）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（廣告 ARPU 續降、AI 稀釋與競爭侵蝕明顯、版稅占比不降）"}],
    "hero": {"rec": vv("rec"), "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                                       [f"@Val!A{VR['tpdcf']}", vv("tpdcf", "B", "n2"), ""],
                                       [f"@Val!A{VR['px']}", vv("px", "B", "n2"), ""]],
             "note": ["@README!A11"]},
    "sections": [],
}
_dir = [{"type": "note", "parts": ["@README!A51"]}] if wb["README"]["A51"].value else []
YC = "FGHIJKL"   # FY2026E–FY2032E
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": _dir + [
    {"type": "note", "parts": ["@README!A5"]},
    {"type": "theme", "title": "營收（百萬歐元，依報告分部堆疊）與毛利率、營業利益率：FY2024A–FY2032E（情境 B）", "x": f"@PL!D{HR}:L{HR}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": f"@PL!D{PB['rev']}:L{PB['rev']}",
     "bars": [{"name": [f"@PL!A{PB[k]}"], "y": f"@PL!D{PB[k]}:L{PB[k]}", "color": c} for k, c in (("prem", "#0b7a80"), ("ads", "#c29a2b"))],
     "lines": [{"name": [f"@PL!A{PB['gm']}"], "y": f"@PL!D{PB['gm']}:L{PB['gm']}", "axis": "r", "color": "#3b3838", "labels": True},
               {"name": [f"@PL!A{PB['om']}"], "y": f"@PL!D{PB['om']}:L{PB['om']}", "axis": "r", "color": "#6f6bae", "dash": True}],
     "caption": "堆疊＝Premium（訂閱）與 Ad-Supported（廣告）營收；折線＝毛利率與營業利益率（右軸）。FY2024A 分部為重編前口徑、FY2025A 起為重編後；FY2026E＝前三季實績＋第四季預測；其後為情境 B。"},
    {"type": "h3", "text": "命題與核心問題"},
    {"type": "list", "items": ["@README!A3", "@README!A4"]},
    {"type": "theme", "title": "核心問題的量：廣告營收、留在公司的版稅節省、侵蝕造成的 Premium 營收損失（百萬歐元；情境 B），與音樂版稅占營收", "x": f"@PL!G{HR}:L{HR}", "fmt": "n0", "fmt_r": "p1", "stack": False, "pad": 1.3,
     "bars": [{"name": [f"@PL!A{PB['ads']}"], "y": f"@PL!G{PB['ads']}:L{PB['ads']}", "color": "#c29a2b"},
              {"name": [f"@PL!A{PB['ai_kept']}"], "y": f"@PL!G{PB['ai_kept']}:L{PB['ai_kept']}", "color": "#0b7a80"},
              {"name": [f"@PL!A{PB['ero_loss']}"], "y": f"@PL!G{PB['ero_loss']}:L{PB['ero_loss']}", "color": "#d9a08f"}],
     "lines": [{"name": [f"@PL!A{PB['roy_r']}"], "y": f"@PL!G{PB['roy_r']}:L{PB['roy_r']}", "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "FY2027E–FY2032E。版稅占比 FY2025A 由公司自述的年度支付金額推得（Interested-party 推 Derived）；版稅占比下降速度、侵蝕幅度與廣告 ARPU 年增均為 Assumed；折線為音樂版稅占營收（右軸）。"},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [f"@README!A{r}" for r in (6, 7, 8, 9, 10)]},
    {"type": "h3", "text": "情境分化依據"},
    {"type": "note", "parts": ["@README!A13"]}]}
valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（美元／股；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR[k]}", "value": f"@Val!B{VR[k]}", "series": sr} for k, sr in (("tpdcf", 1), ("tpcomp", 2), ("tp", 0), ("cons", 1))],
     "ref": {"label": f"@Val!A{VR['px']}", "value": f"@Val!B{VR['px']}"}},
    {"type": "note", "parts": ["@Val!A2"]},
    {"type": "note", "parts": ["@README!A12"]},
    {"type": "note", "parts": ["@README!A41"]},
    {"type": "note", "parts": ["@README!A42"]},
    {"type": "note", "parts": ["@README!A43"]},
    {"type": "kv", "items": [[f"@Val!A{VR['tvck']}", vv("tvck")], [f"@Val!A{VR['tvsh']}", vv("tvsh", "C", "p1")]]},
    {"type": "table", "caption": "DCF（股票薪酬加回）讀數，只作對照、不進加權目標價", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@Recon!A{RCR['sbc'] + 2 + i}"] + [f"@Recon!{c}{RCR['sbc'] + 2 + i}|{'n1' if i < 3 else 'n2'}" for c in "BCD"] for i in range(5)] + [[f"@Recon!A{RCR['sbc_tp']}", f"@Recon!B{RCR['sbc_tp']}|n2", "", ""]]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值", "說明"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f), f"@Val!E{VR[k]}"] for k, f in (("tpdcf", "n2"), ("tpcomp", "n2"), ("tp", "n2"), ("px", "n2"), ("cons", "n2"), ("up", "sp1"), ("upc", "sp1"), ("tier", ""), ("val_rating", ""), ("gate_val", "n0"), ("gate_chk", ""), ("rec", ""))]},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("rf", "p2"), ("rf_flag", ""), ("beta", "n2"), ("erp", "p1"), ("ke", "p2"), ("kdat", "p2"), ("wacc", "p2"), ("ronic", "p2"), ("g", "p1"))]},
    {"type": "table", "caption": "DCF 彙總（三情境；百萬歐元，每股值為美元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['pvx']}-{VR['dcf12']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n1", "n1", "n1"],
                "row_fmt": {str(VR["tvsh"]): {c: "p1" for c in "BCD"}, str(VR["shv"]): {c: "n2" for c in "BCD"}, str(VR["shvf"]): {c: "n2" for c in "BCD"}, str(VR["nonop_ps"]): {c: "n2" for c in "BCD"}, str(VR["dcf12"]): {c: "n2" for c in "BCD"}}}},
    {"type": "note", "parts": ["@README!A44"]}, {"type": "note", "parts": ["@README!A45"]},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("ps_med", "n2"), ("rel", "n2"), ("ps_x", "n2"), ("ttm_el", "n2"))]},
    {"type": "table", "caption": "Comparable 主腿：同業中位 P/S 乘相對倍數乘 TTM 營收（百萬歐元；每股為美元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['ttm_t']}-{VR['ps_ps']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n1", "n1", "n1"],
                "row_fmt": {str(VR["ps_eq"]): {c: "n0" for c in "BCD"}, str(VR["ps_ps"]): {c: "n2" for c in "BCD"}}}},
    {"type": "table", "caption": "同業逐家：P/S 主腿（TTM 營收口徑，現價日口徑；資料日與逾期旗標）", "head": ["同業", "P/S（TTM）", "P/S 資料日", "會計準則與計價", "逾期", "群組", "TTM 營收季末"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['peh'] + 1}-{VR['peer_end']}", "cols": list("ABCDEFG"), "fmts": ["", "n2", "date", "", "", "", ""]}},
    {"type": "table", "caption": "本公司現行倍數與 DCF／Comparable 落差分解（情境 B）", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("own_ps", "n2"), ("own_ratio", "n2"), ("own_rerate", "sp1"), ("own_pe", "n1"), ("rm_geo", "n2"), ("rm_ps", "n2"), ("rm_psg", "n2"), ("rm_g", "n2"), ("rm_cg", "p1"), ("rm_pg", "p1"), ("rm_div", "p0"), ("rm_fg", "n2"), ("rm_fpsg", "n2"), ("gp_gap", "n2"), ("gp_sbc", "n2"), ("gp_lev", "n2"), ("gp_rerate", "n2"), ("gp_mult", "n2"), ("gp_time", "n2"), ("gp_chk", "n2"), ("gp_dcfmult", "n2"))]},
    {"type": "table", "caption": "情境目標價與收支關卡", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("t_A", "n2"), ("t_B", "n2"), ("t_C", "n2"), ("wsum", "p0"), ("per", "n1"), ("gate_A", "n0"), ("gate_B", "n0"), ("gate_C", "n0"))]},
    {"type": "table", "caption": "核心問題的終端年讀數（FY2032E；三情境）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@Val!A{VR[k]}"] + [f"@Val!{c}{VR[k]}|{f}" for c in "BCD"] for k, f in (("ai_B", "n0"), ("ai_net", "n0"), ("kl_B", "n0"), ("kn_B", "p1"), ("gm32", "p1"))]}, {"type": "kv", "items": [[f"@Val!A{VR['ai_tp']}", vv("ai_tp", "B", "n0")]]}]}
_main = [b for b in sens_blocks if not b.get("collapse") and b["type"] == "tornado"]
sens = {"id": "sens", "title": "敏感度", "blocks": _main + [{"type": "note", "parts": ["@Sens!A2"]}] + [b for b in sens_blocks if b not in _main]}
revdcf = {"id": "revdcf", "title": "反向 DCF：現價隱含什麼", "blocks": [
    {"type": "note", "parts": ["@RevDCF!A2"]}, {"type": "note", "parts": [f"@RevDCF!A{RVR['sum']}"]},
    {"type": "table", "caption": "現金流折現法（情境 B 營收路徑）：現價隱含值與模型", "head": ["項目", "現價隱含", "模型情境 B"],
     "rows": [[f"@RevDCF!A{RVR['m1']}", f"@RevDCF!B{RVR['m1']}|p1", f"@RevDCF!B{RVR['m0']}|p1"], [f"@RevDCF!A{RVR['evr']}", f"@RevDCF!B{RVR['evr']}|n0", "—"],
              [f"@RevDCF!A{RVR['rv0']}", "—", f"@RevDCF!B{RVR['rv0']}|n0"], [f"@RevDCF!A{RVR['w0']}", "—", f"@RevDCF!B{RVR['w0']}|p2"]]},
    {"type": "table", "caption": "Comparable 主腿：現價隱含的 P/S 與模型", "head": ["項目", "數值"],
     "rows": [[f"@RevDCF!A{RVR[k]}", f"@RevDCF!B{RVR[k]}|{f}"] for k, f in (("smul", "n2"), ("smod", "n2"), ("sps", "n2"))]}]}
pl = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "note", "parts": ["損益表採 IFRS 口徑（法定報表口徑，相當於 GAAP、非 Non-GAAP；百萬歐元）；營業利益含股份薪酬與社會負擔；營收成本含音樂版稅、播客與有聲書內容與交付成本。", f"@PL!A{rm['STD_NOTE']}"]},
    {"type": "theme", "title": "營收（百萬歐元）與毛利率、營業利益率、淨利率：FY2023A–FY2032E（情境 B）", "x": f"@PL!C{STDH}:L{STDH}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.6,
     "bars": [{"name": [f"@PL!A{IX['rev']}"], "y": f"@PL!C{IX['rev']}:L{IX['rev']}", "color": "#6fc7cb"}],
     "lines": [{"name": [f"@PL!A{IX['gm']}"], "y": f"@PL!C{IX['gm']}:L{IX['gm']}", "axis": "r", "color": "#0b7a80", "labels": True},
               {"name": [f"@PL!A{IX['opm']}"], "y": f"@PL!C{IX['opm']}:L{IX['opm']}", "axis": "r", "color": "#c29a2b"},
               {"name": [f"@PL!A{IX['nm']}"], "y": f"@PL!C{IX['nm']}:L{IX['nm']}", "axis": "r", "color": "#6f6bae", "dash": True}],
     "caption": "長條＝營收；三條線＝毛利率、營業利益率、淨利率（右軸）。FY2026E 淨利含前三季財務收入（利息、匯兌與可交換票據公允價值變動；見其他收入列）。"},
    {"type": "table", "caption": "標準損益表（IFRS；百萬歐元，EPS 為歐元）：FY2023A–FY2025A 實績、FY2026E（前三季實績＋第四季預測）–FY2032E 情境 B", "head": head_std,
     "rows": [row_std(k) for k in std_keys] + [[f"@PL!A{RID[k]}"] + [f"@PL!{c}{RID[k]}|p1" for c in C] for k in ("r_rev", "r_gm", "r_opm", "r_nm", "r_niy")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線；FY2027E–FY2032E）", "years": f"@PL!G{HR}:L{HR}",
     "metrics": [met("合併營收（百萬歐元）", "rev", "n0", True), met("Premium 訂閱數（百萬）", "subs", "n1", True), met("廣告營收（百萬歐元）", "ads", "n0", True), met("毛利率", "gm", "p1"), met("營業利益（百萬歐元）", "oi", "n0", True), met("營業利益率", "om", "p1"), met("EPS（歐元）", "eps", "n2", True),
                 met("AI 淨效果：營業利益層（百萬歐元）", "ai_net", "n1", True)]},
    {"type": "table", "caption": "分部與成本對帳（差額應為零）", "head": ["項目", "最大絕對差（百萬歐元）"],
     "rowgen": {"sheet": "PL", "rows": f"{rm['PLSUM'] + 1}-{rm['PLSUM'] + 6}", "cols": ["A", "C"], "fmts": ["", "n3"]}}]}
pct = {"om", "gm", "roy_r", "oc_r", "opx_r"}
dec2 = {"arpu", "adarpu", "fac"}
rf_ = {str(PB[k]): {c: ("p1" if k in pct else ("n2" if k in dec2 else "n1")) for c in YC} for k in PB}
SG, KR = rm["SGR"], rm["KR"]
drivers = {"id": "drivers", "title": "驅動因子：訂閱數、ARPU、廣告與版稅結構", "blocks": [
    {"type": "note", "parts": ["@PL!A2"]},
    {"type": "table", "caption": "報告分部實績與第四季預測（百萬歐元）：FY2025、FY2026 前三季、第四季對第三季季節性、FY2026 第四季預測、FY2026E", "head": ["項目", "@Seg!K3", "@Seg!L3", "@Seg!M3", "@Seg!N3", "@Seg!O3"],
     "rows": [[f"@Seg!B{SG[k]}"] + [f"@Seg!{c}{SG[k]}|{'p1' if (k.startswith('gm_') or c == 'M') else 'n0'}" for c in "KLMNO"] for k in ("prem", "ads", "srev", "c_prem", "c_ads", "scor", "gm_prem", "gm_ads")]},
    {"type": "table", "caption": "用戶指標（百萬，期末）與 ARPU（歐元／月）：季度實績與 FY2026 第四季預測", "head": ["項目"] + [f"@Seg!{c}{KR['mau'] - 1}" for c in "CDEFGHIJKL"],
     "rows": [[f"@Seg!B{KR[k]}"] + [f"@Seg!{c}{KR[k]}|{'n2' if k.startswith('arpu') else 'n0'}" for c in "CDEFGHIJKL"] for k in ("mau", "subs", "admau", "arpu", "arpu_rep")]},
    {"type": "theme", "title": "Premium 訂閱數（百萬，期末）× 情境 A／B／C", "x": f"@PL!F{HR}:L{HR}", "fmt": "n0", "stack": False, "pad": 1.2,
     "bars": [{"name": ["情境 ", s, "：Premium 訂閱數"], "y": f"@PL!F{PR[s]['subs']}:L{PR[s]['subs']}", "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#3b3838"), ("C", "#d9a08f"))],
     "caption": "FY2026E＝第四季預測（第三季期末＋上年第四季淨增）；FY2027 起訂閱數年增由 FY2027 值線性走到 FY2032 值（Assumed），再扣情境侵蝕。"},
    {"type": "table", "caption": "營收與成本推導（情境 B）：平均訂閱數 x ARPU x 十二個月 ＋ 平均廣告 MAU x 廣告 ARPU x 十二個月＝營收；版稅＋其他營收成本＝營收成本", "head": ["項目"] + [f"@PL!{c}{HR}" for c in YC],
     "rowgen": {"sheet": "PL", "rows": f"{PB['subs']}-{PB['ai_net']}", "cols": ["A"] + list(YC), "fmts": [""] + ["n1"] * 7, "row_fmt": rf_}},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照，進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{rm['SCN_ROWS'][k]}", f"@In!D{rm['SCN_ROWS'][k]}|{f}", f"@In!E{rm['SCN_ROWS'][k]}|{f}", f"@In!F{rm['SCN_ROWS'][k]}|{f}"] for k, f in (("scn_adg27", "p0"), ("scn_adg32", "p0"), ("scn_erm", "p1"), ("scn_era", "p1"), ("scn_drr", "p1"), ("scn_w", "p0"))]},
    {"type": "table", "caption": "單一參數區間（基準進主模型；敏感度低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[f"@In!B{INR[k]}", f"@In!D{INR[k]}|{f}", f"@In!E{INR[k]}|{f}", f"@In!F{INR[k]}|{f}", f"@In!G{INR[k]}|tag"]
              for k, f in (("h_q4", "p1"), ("h_subs", "p0"), ("sg27", "p1"), ("sg32", "p1"), ("ag27", "p1"), ("ag32", "p1"), ("am27", "p1"), ("am32", "p1"), ("roy25", "p1"), ("oc_d27", "p1"), ("oc_d32", "p1"), ("opx32", "p1"), ("tax", "p1"),
                           ("wc_k", "p1"), ("beta", "n2"), ("erp", "p1"), ("g_tv", "p1"), ("rel_adj", "n2"), ("w_dcf", "p0")) if k in INR]}]}
recon = {"id": "recon", "title": "對帳：公司指引、市場共識與反解", "blocks": [
    {"type": "note", "parts": ["@Recon!A2"]},
    {"type": "table", "caption": "模型情境 B 與公司指引、共識", "head": ["項目", "年度", "模型情境 B", "指引或共識", "差距", "說明"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['q4rev']}-{RCR['eps27']}", "cols": list("ABCDEF"), "fmts": ["", "", "n1", "n1", "sp1", ""],
                "row_fmt": {str(RCR["q4gm"]): {"C": "p1", "D": "p1"}, str(RCR["eps27"]): {"C": "n2", "D": "n2"}}}},
    {"type": "table", "caption": "公司長期目標（投資人日，有立場的一方）與模型同年預估對照", "head": ["項目", "情境 A", "情境 B", "情境 C", "公司目標", "說明"],
     "rows": [[f"@Recon!A{RCR[k]}"] + [f"@Recon!{c}{RCR[k]}|p1" for c in "BCDE"] + [f"@Recon!F{RCR[k]}"] for k in ("t30g", "t30m", "t30gm")]},
    {"type": "table", "caption": "推得 Premium ARPU（期初期末平均訂閱數）vs 公司揭露 ARPU（日平均訂閱數）：FY2026 前三季，同為重編後口徑", "head": ["季別", "推得 ARPU（歐元／月）", "公司揭露 ARPU（歐元／月）", "差距", "說明"],
     "rows": [[f"@Recon!A{RCR['arm'] + i}", f"@Recon!C{RCR['arm'] + i}|n2", f"@Recon!D{RCR['arm'] + i}|n2", f"@Recon!E{RCR['arm'] + i}|sp1", f"@Recon!F{RCR['arm'] + i}"] for i in range(1, 4)]},
    {"type": "table", "caption": "共識目標價", "head": ["項目", "模型", "共識", "差距", "說明"],
     "rows": [[f"@Recon!A{RCR['tpc'] + 1}", f"@Recon!C{RCR['tpc'] + 1}|n2", f"@Recon!D{RCR['tpc'] + 1}|n2", f"@Recon!E{RCR['tpc'] + 1}|sp1", f"@Recon!F{RCR['tpc'] + 1}"]]},
    {"type": "table", "caption": "整本重算反解：加權目標價等於現價所需的主導變數值", "head": ["項目", "反解值", "基準", "相對基準", "說明"],
     "rows": [[f"@Recon!A{RCR['solve_key']}", f"@Recon!C{RCR['solve_key']}", "", "", f"@Recon!F{RCR['solve_key']}"], [f"@Recon!A{RCR['solve_val']}", f"@Recon!C{RCR['solve_val']}|p2", f"@Recon!D{RCR['solve_val']}|p2", f"@Recon!E{RCR['solve_val']}|sp1", f"@Recon!F{RCR['solve_val']}"],
              [f"@Recon!A{RCR['solve_chk']}", f"@Recon!C{RCR['solve_chk']}|n2", f"@Recon!D{RCR['solve_chk']}|n2", "", f"@Recon!F{RCR['solve_chk']}"]]}]}
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["build_id", f"@Sens!D{rm['SE_BID']}"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "h3", "text": "本版要點、診斷與限制"},
    {"type": "list", "items": ["@README!A2", "@README!A30", "@README!A41", "@README!A14", "@README!A15", "@README!A50", "@README!A16", "@README!A17", "@README!A46", "@README!A47", "@README!A48", "@README!A49", "@README!A52", "@README!A53"]},
    {"type": "h3", "text": "市場資料日期與失效條件"},
    {"type": "list", "items": ["@README!A29", "@README!A31"]},
    {"type": "table", "caption": "風險登錄", "head": ["風險", "是否建模", "理由", "觀察指標"], "rowgen": {"sheet": "README", "rows": "34-39", "cols": ["A", "B", "C", "D"]}},
    {"type": "table", "collapse": True, "summary": "展開：驅動 → 推導對照表", "head": ["頁", "輸入", "推導量", "因果方向"], "rowgen": {"sheet": "README", "rows": "20-27", "cols": ["A", "B", "C", "D"]}},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"Recon": ["A", "F"], "In": ["B", "I"], "Q": ["A"], "README": ["A"]}, "empty": "沒有標為未找到的項目。"}]}
cfg["sections"] = [thesis, valuation, sens, revdcf, pl, drivers, recon, status]
json.dump(cfg, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok")
