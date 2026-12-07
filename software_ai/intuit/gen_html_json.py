# 由 build_intuit.py 的列號對照（rowmap.json）產生 html.json（列號隨模型變動，勿手改 html.json）。
# 用法：python3 gen_html_json.py <成品 xlsx> <rowmap.json> html.json
import json, sys, openpyxl
X, RM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
rm = json.load(open(RM, encoding="utf-8"))
wb = openpyxl.load_workbook(X, data_only=True)
IR, SR, PR, STR, SPR, VR, DR, RV, RCR = (rm[k] for k in ("IR", "SR", "PR", "STR", "SPR", "VR", "DR", "RV", "RCR"))
SB = SR["B"]; PHDR = 5
def yrs(sh, r, c1="C", c2="L"): return f"@{sh}!{c1}{r}:{c2}{r}"
def find(sh, text, col=1):
    ws = wb[sh]
    for r in range(1, ws.max_row + 1):
        if str(ws.cell(r, col).value or "").startswith(text): return r
    raise KeyError((sh, text))
rec_r = VR["rec"]
tornL, tornH = [], []
for r in rm["SE_ROWS"]:
    side = wb["Sens"].cell(r, 3).value; v = wb["Sens"].cell(r, 5).value
    if isinstance(v, (int, float)) and abs(v) >= 0.001:
        (tornL if side == "低" else tornH).append(r)
cfg = {
 "company": "Intuit", "ticker": "INTU", "thesis": "@README!A3",
 "question": "AI 對 Intuit 是增量還是侵蝕：Intuit Assist 與代理的取用費增量與記錄系統加深，能否抵過通用模型取代自助型報稅（TurboTax）、繞過 Credit Karma 轉介的侵蝕與推論成本",
 "scenarios": [{"key": "A", "name": "情境 A（被取代低、代理加深、任務量與單價佳）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（被取代高、代理繞過、任務量與單價差）"}],
 "wide_text": True, "layout": "v1.3",
 "hero": {"rec": f"@Val!B{rec_r}", "tiles": [[f"@Val!A{VR['tp']}", f"@Val!B{VR['tp']}|n2", ["上檔空間 ", f"@Val!B{VR['up']}|sp1"]], [f"@Val!A{VR['tp_ref']}", f"@Val!B{VR['tp_ref']}|n2", ["上檔空間 ", f"@Val!C{VR['tp_ref']}|sp1"]], [f"@Val!A{VR['px']}", f"@Val!B{VR['px']}|n2", ""]],
          "note": ["@README!A13"]},
 "sections": [
  {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "note", "parts": ["@README!A5"]},
    {"type": "theme", "title": "營收（十億美元，依營收線堆疊）：FY2027E–FY2033E（情境 B）", "x": f"@Seg!F{SB['hdr']}:L{SB['hdr']}",
     "fmt": "n0", "stack": True, "pad": 1.15, "total": f"@Seg!F{SB['rev']}:L{SB['rev']}",
     "bars": [{"name": [f"@Seg!A{SB[k]}"], "y": f"@Seg!F{SB[k]}:L{SB[k]}", "color": c} for k, c in (("qbo", "#6fa8dc"), ("osv", "#0b7a80"), ("agent", "#c29a2b"), ("dsk", "#999999"), ("tt", "#b4472f"), ("ck", "#d9a08f"), ("pt", "#c9c9c9"), ("mc", "#7f6a9e"))],
     "caption": "堆疊＝QuickBooks Online、Online Services（不含 Mailchimp）、代理取用費增量（本模型拆分，歸 GBS）、Desktop Ecosystem、TurboTax、Credit Karma、ProTax、Mailchimp；單位為百萬美元，圖軸以十億計；官方營運分部為 Global Business Solutions、Consumer、Mailchimp 三個，營收線依公司揭露。"},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [f"@README!A{r}" for r in range(6, 11)]},
    {"type": "h3", "text": "本版要點"},
    {"type": "list", "items": [f"@README!A{r}" for r in range(15, 20)]}]},
  {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "目標價與現價（美元；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR[k]}", "value": f"@Val!B{VR[k]}", "series": sr} for k, sr in (("dcf_tp", 1), ("comp_tp", 2), ("tp", 0))],
     "ref": {"label": f"@Val!A{VR['px']}", "value": f"@Val!B{VR['px']}"}},
    {"type": "note", "parts": [f"@Val!A{VR['intro']}"]}, {"type": "note", "parts": [f"@Val!A{VR['hint']}"]},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", f"@Val!B{VR[k]}|{f}"] for k, f in (("ke", "p2"), ("kdat", "p2"), ("wacc", "p2"), ("ronic", "p2"), ("g", "p2"))]},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", f"@Val!B{VR[k]}|{f}"] for k, f in (("rm_cur_tp", "n2"), ("rm_cur_up", "sp1"), ("rm_flip", "n3"), ("rm_low", "n3"), ("rm_vs_low", "sp1"))]},
    {"type": "table", "caption": "結論（情境加權）", "head": ["項目", "數值", "對照"], "rowgen": {"sheet": "Val", "rows": f"{VR['dcf_tp']}-{VR['rec']}", "cols": ["A", "B"], "fmts": ["", "n2"], "row_fmt": {str(VR['up']): {"B": "sp1"}, str(VR['gate_chk']): {"B": ""}, str(VR['rec']): {"B": ""}}}},
    {"type": "table", "caption": "DCF 彙總（三情境）", "head": ["項目", "情境 A", "情境 B", "情境 C"], "rowgen": {"sheet": "Val", "rows": f"{VR['pvx']}-{VR['tvsh']}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1"], "row_fmt": {str(VR['tvsh']): {c: "p1" for c in "CDE"}, str(VR['vps0']): {c: "n2" for c in "CDE"}, str(VR['dcf12']): {c: "n2" for c in "CDE"}}}},
    {"type": "table", "caption": "DCF（股票薪酬加回）讀數（只作對照，不進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"], "rowgen": {"sheet": "Val", "rows": f"{VR['sb_pvx']}-{VR['sb_dcf12']}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1"], "row_fmt": {str(VR['sb_vps0']): {c: "n2" for c in "CDE"}, str(VR['sb_dcf12']): {c: "n2" for c in "CDE"}}}},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", f"@Val!B{VR[k]}|{f}"] for k, f in (("sb_tp", "n2"), ("sb_up", "sp1"), ("sb_tpw", "n2"))]},
    {"type": "table", "caption": "Comparable（P/S 主腿）", "head": ["項目", "情境 A", "情境 B", "情境 C"], "rowgen": {"sheet": "Val", "rows": f"{VR['rv']}-{VR['psc12']},{VR['wb']}-{VR['wc']}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1"], "row_fmt": {str(VR['psm']): {c: "x1" for c in "CDE"}, str(VR['psc12']): {c: "n2" for c in "CDE"}, str(VR['ps_nci']): {c: "n1" for c in "CDE"}, str(VR['wb']): {c: "n2" for c in "CDE"}, str(VR['wc']): {c: "sp1" for c in "CDE"}}}},
    {"type": "table", "collapse": True, "summary": "展開：同業倍數與淨現金", "head": ["項目", "數值"], "rowgen": {"sheet": "Val", "rows": f"{VR['cashx']}-{VR['sh']},{VR['pp1']}-{VR['pp_own_hist']}", "cols": ["A", "B"], "fmts": ["", "n2"]}}]},
  {"id": "sens", "title": "敏感度", "blocks": [
    {"type": "tornado", "title": "加權目標價相對基準：輸入取低值（一次改一個，整本重算）", "sheet": "Sens", "rows": ",".join(map(str, tornL)), "label_col": "A", "value_col": "E", "fmt": "sp1"},
    {"type": "tornado", "title": "加權目標價相對基準：輸入取高值（一次改一個，整本重算）", "sheet": "Sens", "rows": ",".join(map(str, tornH)), "label_col": "A", "value_col": "E", "fmt": "sp1"},
    {"type": "note", "parts": ["@Sens!A1"]},
    {"type": "table", "collapse": True, "summary": "展開：全部案例（含 DCF 單法與投資建議）", "head": ["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（美元）", "投資建議"],
     "rowgen": {"sheet": "Sens", "rows": f"{rm['HDR_R']+1}-{rm['SE_END']}", "cols": list("ABCDEFGHI"), "fmts": ["", "", "", "n2", "sp1", "", "n2", "n2", ""]}},
    {"type": "kv", "items": [["build_id", "@Sens!D3"], ["模型狀態", "@Sens!D4"], ["@Sens!A5", "@Sens!D5|n2"], ["@Sens!A6", "@Sens!D6|n2"]]}]},
  {"id": "revdcf", "title": "反向 DCF：現價隱含什麼", "blocks": [
    {"type": "note", "parts": ["@RevDCF!A1"]}, {"type": "note", "parts": ["@RevDCF!A2"]},
    {"type": "table", "caption": "現價隱含值與模型基準（情境 B）", "head": ["項目", "數值"], "rowgen": {"sheet": "RevDCF", "rows": f"{RV['v0']}-{RV['ps_peer']}", "cols": ["A", "B"], "fmts": ["", "n2"],
      "row_fmt": {str(RV[k]): {"B": f} for k, f in (("m_fy32", "p1"), ("m_imp", "p1"), ("scale", "n2"), ("ps_imp", "x1"), ("ps_peer", "x1"), ("gap", "n0"), ("k_m", "n0"), ("ev0", "n0"), ("ev_imp", "n0"), ("d_m", "n2"))}}}]},
  {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "note", "parts": ["@PL!A1"]}, {"type": "note", "parts": ["@PL!A2"]},
    {"type": "theme", "title": "營收（十億美元）與營業利益率：FY2024A–FY2033E（情境 B）", "x": yrs("PL", PHDR), "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.3,
     "bars": [{"name": [f"@PL!A{STR['營收']}"], "y": yrs("PL", STR["營收"]), "color": "#6fa8dc"}],
     "lines": [{"name": [f"@PL!A{STR['營業利益率']}"], "y": yrs("PL", STR["營業利益率"]), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝營收（百萬美元，軸以十億計）；折線＝GAAP 營業利益率（右軸）。FY2027E 為第一季實績加其餘三季預估，FY2028E 起為情境 B。"},
    {"type": "table", "caption": "標準損益表（US GAAP，非 Non-GAAP 調整口徑；百萬美元，EPS 為美元）：FY2024A–FY2026A 實績、FY2027E（第一季實績＋其餘三季預估）、FY2028E–FY2033E 情境 B", "head": ["項目"] + [f"@PL!{c}{PHDR}" for c in "CDEFGHIJKL"],
     "rowgen": {"sheet": "PL", "rows": f"{STR['營收']}-{STR['淨利年增率']}", "cols": ["A"] + list("CDEFGHIJKL"), "fmts": [""] + ["n0"] * 10,
                "row_fmt": {**{str(STR[n]): {c: "p1" for c in "CDEFGHIJKL"} for n in ("營收年增率", "毛利率", "營業利益率", "淨利率", "淨利年增率")}, str(STR["EPS（US GAAP 稀釋，美元）"]): {c: "n2" for c in "CDEFGHIJKL"}}}},
    {"type": "note", "parts": [f"@PL!A{STR['淨利年增率']+1}"]},
    {"type": "theme", "title": "FCFF：情境 A／B／C（十億美元）", "x": f"@PL!F{PHDR}:L{PHDR}", "fmt": "n0", "stack": False, "pad": 1.2,
     "bars": [{"name": ["情境 ", s, "：FCFF"], "y": f"@PL!F{PR[s]['fcff']}:L{PR[s]['fcff']}", "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#3b3838"), ("C", "#d9a08f"))],
     "caption": "三情境的無槓桿自由現金流（百萬美元，軸以十億計）；FY2027E 為全年（含第一季實績）；情境差異來自 TurboTax 與 Credit Karma 的被取代率、代理加深或繞過、任務量、每任務單價與推論成本。"},
    {"type": "table", "caption": "分部營收（情境 B；官方營運分部與營收線）", "head": ["項目"] + [f"@PL!{c}{PHDR}" for c in "CDEFGHIJKL"],
     "rowgen": {"sheet": "PL", "rows": f"{min(SPR.values())}-{max(SPR.values())}", "cols": ["A"] + list("CDEFGHIJKL"), "fmts": [""] + ["n0"] * 10}},
    {"type": "table", "caption": "核對（應為零）", "head": ["項目"] + [f"@PL!{c}{PHDR}" for c in "CDEFGHIJKL"],
     "rowgen": {"sheet": "PL", "rows": f"{rm['CK']}-{rm['CK']+4}", "cols": ["A"] + list("CDEFGHIJKL"), "fmts": [""] + ["n3"] * 10}}]},
  {"id": "drivers", "title": "驅動因子：被取代風險、代理任務與推論成本", "blocks": [
    {"type": "note", "parts": ["@Seg!A1"]}, {"type": "note", "parts": ["@Seg!A2"]},
    {"type": "theme", "title": "AI 淨效果的三個分項（情境 B；十億美元）", "x": f"@Seg!F{SB['hdr']}:L{SB['hdr']}", "fmt": "n1", "stack": False, "pad": 1.2,
     "bars": [{"name": [f"@Seg!A{SB[k]}"], "y": f"@Seg!F{SB[k]}:L{SB[k]}", "color": c} for k, c in (("incr", "#0b7a80"), ("eros", "#c29a2b"), ("inf", "#b4472f"))],
     "lines": [{"name": [f"@Seg!A{SB['net']}"], "y": f"@Seg!F{SB['net']}:L{SB['net']}", "color": "#3b3838", "labels": True}],
     "caption": "長條＝代理取用費增量、對照路徑侵蝕（TurboTax、Credit Karma、線上產品）、推論成本（皆為正數，侵蝕為負時表示代理加深）；折線＝AI 淨效果。百萬美元，軸以十億計。推論成本取 Tokenomics 市場價。"},
    {"type": "table", "caption": "營收推導（情境 B；百萬美元除另註）", "head": ["項目"] + [f"@Seg!{c}{SB['hdr']}" for c in "FGHIJKL"],
     "rowgen": {"sheet": "Seg", "rows": f"{SB['gcq']}-{SB['chk_seg']}", "cols": ["A"] + list("FGHIJKL"), "fmts": [""] + ["n1"] * 7, "row_fmt": {str(SB["price"]): {c: "n3" for c in "FGHIJKL"}, str(SB["gcq"]): {c: "p1" for c in "FGHIJKL"}, str(SB["gco"]): {c: "p1" for c in "FGHIJKL"}}}},
    {"type": "table", "caption": "情境驅動（三情境並排，進加權目標價；In 頁情境驅動對照）", "head": [f"@In!{c}{rm['SCN_H']}" for c in "BDEF"],
     "rowgen": {"sheet": "In", "rows": f"{rm['SCN_H']+1}-{rm['SCN_H']+6}", "cols": ["B", "D", "E", "F"], "fmts": ["", "p1", "p1", "p1"]}},
    {"type": "table", "caption": "單一參數區間（In 頁；基準進主模型，敏感度低／高只用於敏感度頁、不進目標價）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rowgen": {"sheet": "In", "rows": f"4-{max(v for k, v in IR.items() if not k.startswith(('rho_', 'gt0_', 'dp_', 'ds_', 'tp_w')))}", "cols": ["B", "D", "E", "F", "G"], "fmts": ["", "n3", "n3", "n3", ""]}}]},
  {"id": "recon", "title": "對帳：公司指引與共識", "blocks": [
    {"type": "note", "parts": ["@Recon!A1"]},
    {"type": "table", "caption": "指引與共識對照", "head": ["項目", "本模型", "指引低", "指引高", "共識", "說明"], "rowgen": {"sheet": "Recon", "rows": f"{RCR['h1']+1}-{RCR['c3']}", "cols": list("ABCDEF"), "fmts": ["", "n3", "n3", "n3", "n3", ""]}},
    {"type": "table", "caption": "口徑與未找到", "head": ["項目"], "rowgen": {"sheet": "Recon", "rows": f"{RCR['c3']+2}-{wb['Recon'].max_row}", "cols": ["A"], "fmts": [""]}}]},
  {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"], ["Tokenomics 快照", "@Sources!B3"]]},
    {"type": "h3", "text": "市場資料日期與失效條件"},
    {"type": "list", "items": ["@README!A21", "@README!A22"]},
    {"type": "table", "caption": "風險登錄", "head": ["風險", "是否建模", "理由", "觀察指標"], "rowgen": {"sheet": "README", "rows": "25-29", "cols": list("ABCD")}},
    {"type": "table", "collapse": True, "summary": "展開：每頁的輸入、推導量與因果方向", "head": ["頁", "輸入", "推導量", "因果方向"], "rowgen": {"sheet": "README", "rows": "34-37", "cols": list("ABCD")}},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"Recon": ["A", "F"], "In": ["B", "H"], "Q": ["A"]}, "empty": "沒有標為未找到的項目。"}]}
 ]}
json.dump(cfg, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("html.json 寫出")
