# 由 build_bandainamco.py 的列號對照（rowmap）產生 html.json（個股 HTML 版面規格 v1.3；數字與文字全取自 xlsx）。
# 用法：python3 gen_html_json.py <成品 xlsx> <rowmap.json> html.json
import json, sys, openpyxl
X, RM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
rm = json.load(open(RM, encoding="utf-8")); wb = openpyxl.load_workbook(X, data_only=True)
R, IX, VR, RVR, RCR, RDR, SEM, INR = rm["R"], rm["IX"], rm["VR"], rm["RVR"], rm["RCR"], rm["RDR"], rm["SE"], rm["INR"]
ph = rm["HD"]; GATE = rm["GATE"]
def rg(sh, r, c1="C", c2="L"): return f"@{sh}!{c1}{r}:{c2}{r}"
fmtu = lambda u: {"比率": "p1", "日圓": "n0", "百萬股": "n2", "百萬本": "n1", "人": "n0"}.get(u, "n1")
PLW = wb["PL"]
def rowx(r, cols="CDEFGHIJKL"): return [f"@PL!A{r}"] + [f"@PL!{c}{r}|{fmtu(PLW.cell(r, 2).value)}" for c in cols]
head = [f"@PL!A{ph}"] + [f"@PL!{c}{ph}" for c in "CDEFGHIJKL"]
th_chart = {"type": "theme", "title": "營收（十億日圓，依官方報告分部堆疊）與營業利益率：FY2023A–FY2032E（情境 B）", "x": rg("PL", ph), "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
            "total": rg("PL", R["B"]["rev"]),
            "bars": [{"name": [f"@PL!A{R['B'][k]}"], "y": rg("PL", R["B"][k]), "color": c} for k, c in (("r_t", "#6fa8dc"), ("r_d", "#0b7a80"), ("r_v", "#9a8fc9"), ("r_a", "#c29a2b"), ("r_o", "#b7b7b7"), ("r_adj", "#e6b8af"))],
            "lines": [{"name": [f"@PL!A{IX['opm']}"], "y": rg("PL", IX["opm"]), "axis": "r", "color": "#3b3838", "labels": True}],
            "caption": "堆疊＝五個官方報告分部（Toys and Hobby、Digital、Visual and Music、Amusement、Other，含分部間）與 Adjustments（分部間消除，負值）；折線＝合併營業利益率（右軸）。FY2027E 起為情境 B（基準）。"}
sens_ws = wb["Sens"]
def num(c, r): return isinstance(sens_ws[f"{c}{r}"].value, (int, float))
t1, t2 = SEM["T1"], SEM["T2"]
tors = []
for col, side in (("B", "低"), ("C", "高")):
    rows = [r for r in range(t1, t2 + 1) if num(col, r)]
    big = [r for r in rows if abs(sens_ws[f"{col}{r}"].value) >= 0.1] or rows
    small = [r for r in rows if r not in big and abs(sens_ws[f"{col}{r}"].value) >= 0.0005]
    tors.append({"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": col, "fmt": "sp1", "rows": ",".join(map(str, big)),
                 "title": f"加權目標價相對基準：輸入取{side}值，變動達兩位數百分比的案例（未達者摺疊於下）"})
    if small:
        tors.append({"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": col, "fmt": "sp1", "rows": ",".join(map(str, small)), "collapse": True,
                     "summary": f"展開：加權目標價相對基準：輸入取{side}值，未達兩位數的案例", "title": f"加權目標價相對基準：輸入取{side}值（其餘案例）"})
case_tbl = {"type": "table", "collapse": True, "summary": "展開：全部案例（含 DCF 單法、評等與收支關卡）", "head": ["驅動", "設定", "方向", "加權目標價", "相對基準", "DCF 目標價", "DCF 變動（日圓）", "投資建議", "收支關卡 B"],
            "rowgen": {"sheet": "Sens", "rows": f"{SEM['HDR'] + 1}-{SEM['END']}", "cols": ["A", "B", "C", "D", "E", "F", "G", "H", "I"], "fmts": ["", "", "", "n0", "sp1", "n0", "n0", "", "n1"]}}
kreq_tbl = {"type": "table", "caption": "反解（整本重算）：支持現價與評等邊界所需值", "head": [f"@Sens!{c}{SEM['K0'] + 1}" for c in "ABCDE"],
            "rows": [[f"@Sens!A{r}"] + [f"@Sens!{c}{r}|n3" for c in "BCDE"] for r in SEM["KR"].values()]}
vrows = lambda a, b: f"{VR[a]}-{VR[b]}"
cfg = {
 "company": "萬代南夢宮控股（Bandai Namco）", "ticker": "7832", "thesis": f"@README!A{RDR['thesis']}",
 "question": "AI 只直接作用於 Digital 分部（約三成營收、約兩成分部利益）：開發與內容成本節省能否蓋過單價與注意力侵蝕；Toys and Hobby 的 IP 週期能撐多久；現價與歷史相對倍數（遠低於同業）是否合理",
 "scenarios": [{"key": "A", "name": "情境 A（AI 節省大、侵蝕小）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（節省小、侵蝕大）"}],
 "wide_text": True, "layout": "v1.3",
 "hero": {"rec": f"@Val!B{VR['rec']}", "tiles": [[f"@Val!A{VR['tp']}", f"@Val!B{VR['tp']}|n0", ["上檔空間 ", f"@Val!B{VR['up']}|sp1"]],
                                               [f"@Val!A{VR['tpdcf']}", f"@Val!B{VR['tpdcf']}|n0", ["上檔空間 ", f"@Val!B{VR['upd']}|sp1"]],
                                               [f"@Val!A{VR['tpcomp']}", f"@Val!B{VR['tpcomp']}|n0", ["上檔空間 ", f"@Val!B{VR['upc']}|sp1"]],
                                               [f"@Val!A{VR['px']}", f"@Val!B{VR['px']}|n0", ""]],
          "note": [f"@README!A{RDR['hero']}"]},
 "sections": [
  {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "note", "parts": [f"@README!A{RDR['rec']}", f"@README!A{RDR['bnd']}"]}, th_chart,
    {"type": "h3", "text": "命題"}, {"type": "list", "ordered": True, "items": [f"@README!A{RDR['p' + str(i)]}" for i in (1, 2, 3, 4)]},
    {"type": "note", "collapse": True, "summary": "展開：命題回覆", "parts": [f"@README!A{RDR['ans1']}", f"@README!A{RDR['ans2']}", f"@README!A{RDR['ans3']}"]},
    {"type": "h3", "text": "重點觀察"}, {"type": "list", "ordered": True, "items": [f"@README!A{RDR['o' + str(i)]}" for i in range(1, 6)]}]},
  {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（日圓；豎線＝現價）", "fmt": "n0",
     "items": [{"label": f"@Val!A{VR[k]}", "value": f"@Val!B{VR[k]}", "series": sr} for k, sr in (("tpdcf", 1), ("tpcomp", 2), ("tp", 0), ("cons", 1))],
     "ref": {"label": f"@Val!A{VR['px']}", "value": f"@Val!B{VR['px']}"}},
    {"type": "note", "parts": [f"@Val!A1", f"@Val!A2", f"@README!A{RDR['dist']}"]},
    {"type": "table", "caption": "目標價、上檔空間與評等", "head": ["項目", "數值"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['tpdcf']}-{VR['rec']}", "cols": ["A", "B"], "fmts": ["", "n0"],
                "row_fmt": {str(VR[k]): {"B": f} for k, f in (("up", "sp1"), ("upd", "sp1"), ("upc", "sp1"), ("vrate", ""), ("gate", "n1"), ("gatej", ""), ("rec", ""), ("wts", "p0"))}}},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", f"@Val!B{VR[k]}|{f}"] for k, f in (("rf", "p2"), ("ke", "p2"), ("wacc", "p2"), ("ronic", "p2"))]},
    {"type": "table", "caption": "終值自洽檢查（DCF 規格；只標示，不擋建置）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['tv_ebit']}-{VR['tv_imp']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "", "", ""], "row_fmt": {str(VR["tv_ratio"]): {c: "n2" for c in "BCD"}, str(VR["tv_imp"]): {"B": "n2", "C": "", "D": ""}, str(VR["tv_rank"]): {"B": "", "C": "", "D": ""}}}},
    {"type": "kv", "items": [[f"@Val!A{VR['tv_flag']}", f"@Val!B{VR['tv_flag']}"]]},
    {"type": "table", "caption": "DCF 彙總（三情境）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['pvx']}-{VR['comp']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n0", "n0", "n0"],
                "row_fmt": {str(VR["tvsh"]): {c: "p1" for c in "BCD"}, str(VR["pm"]): {"B": "n2", "C": "", "D": ""}}}},
    {"type": "table", "caption": "DCF 與 Comparable 落差分解（情境 B）與現行倍數", "head": ["項目", "數值"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['gap']}-{VR['rel']}", "cols": ["A", "B"], "fmts": ["", "n0"], "row_fmt": {str(VR["mdcf"]): {"B": "n2"}, str(VR["gap_c"]): {"B": "n3"}, str(VR["cur"]): {"B": "n2"}, str(VR["rel"]): {"B": "n2"}}}},
    {"type": "note", "parts": [f"@Val!B{VR['stale']}", f"@README!A{RDR['rm1']}", f"@README!A{RDR['rm2']}"]},
    {"type": "table", "caption": "DCF（股票薪酬加回）對照：只作對照，不進加權目標價", "head": ["項目", "情境 A", "情境 B", "情境 C", "情境加權", "說明"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['sb0']}-{RCR['sb3']}", "cols": list("ABCDEF"), "fmts": ["", "n0", "n0", "n0", "n0", ""]}},
    {"type": "note", "parts": [f"@Recon!A{RCR['sbs']}"]}]},
  {"id": "sens", "title": "敏感度", "blocks": tors + [{"type": "note", "parts": ["@Sens!A1", "@Sens!A2"]}, case_tbl, kreq_tbl,
    {"type": "kv", "items": [[f"@Sens!A{SEM['ST']}", f"@Sens!D{SEM['ST']}"], ["build_id", f"@Sens!D{SEM['BID']}"]]}]},
  {"id": "revdcf", "title": "反向 DCF：現價隱含什麼", "blocks": [
    {"type": "note", "parts": ["@RevDCF!A2", f"@RevDCF!B{RVR['sum']}"]},
    {"type": "table", "caption": "現價隱含值與模型", "head": ["項目", "數值"],
     "rows": [[f"@RevDCF!A{RVR[k]}", f"@RevDCF!B{RVR[k]}|{f}"] for k, f in (("evreq", "n0"), ("m1", "p1"), ("m0", "p1"), ("gapm", "n1"), ("mdc", "n2"))]}]},
  {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "note", "parts": ["@PL!A1"]},
    {"type": "theme", "title": "營收（十億日圓）與毛利率、營業利益率、淨利率：FY2023A–FY2032E（情境 B）", "x": rg("PL", ph), "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.6,
     "bars": [{"name": [f"@PL!A{IX['rev']}"], "y": rg("PL", IX["rev"]), "color": "#6fc7cb"}],
     "lines": [{"name": [f"@PL!A{IX[k]}"], "y": rg("PL", IX[k]), "axis": "r", "color": c, "labels": k == "gm"} for k, c in (("gm", "#0b7a80"), ("opm", "#c29a2b"), ("nm", "#6f6bae"))],
     "caption": "長條＝營收；線＝毛利率、營業利益率、淨利率（右軸）。營業成本與銷管費只是營業利益下的拆分，不影響營業利益。"},
    {"type": "table", "caption": "標準損益表（GAAP：日本會計準則，財報口徑，為公司主要使用的口徑；十億日圓，EPS 為日圓）：FY2023A–FY2026A 實績、FY2027E–FY2032E 情境 B", "head": head,
     "rows": [rowx(IX[k]) for k in ("rev", "yoy", "cogs", "gp", "gm", "opx", "oi", "opm", "non", "pti", "tax", "ni", "nm", "eps")] + [{"sub": f"@PL!A{IX['ratio']}"}, rowx(IX["niy"])]},
    {"type": "note", "parts": ["@PL!A2"]},
    {"type": "table", "caption": "分部對帳（應為零）", "head": ["項目"] + [f"@PL!{c}{ph}" for c in "CDEFGHIJKL"],
     "rowgen": {"sheet": "PL", "rows": f"{rm['CK1']}-{rm['CK3']}", "cols": ["A", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L"], "fmts": [""] + ["n3"] * 10}},
    {"type": "table", "caption": "收支關卡", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "CF", "rows": f"{GATE}-{GATE + 4}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n1", "n1", "n1"], "row_fmt": {str(GATE + 4): {c: "" for c in "BCD"}}}}]},
  {"id": "drivers", "title": "驅動因子：分部營收推導", "blocks": [
    {"type": "note", "parts": [f"@README!A{RDR['drv']}"]},
    {"type": "theme", "title": "Digital 營收（十億日圓）× 情境 A／B／C", "x": rg("PL", ph, "F", "L"), "fmt": "n0", "stack": False,
     "bars": [{"name": ["情境 ", s_, "：Digital"], "y": rg("PL", R[s_]["r_d"], "F", "L"), "color": c} for s_, c in (("A", "#7fb8bb"), ("B", "#3b3838"), ("C", "#d9a08f"))],
     "caption": "Digital＝家庭用遊戲（本數 × 單價）＋網路內容與其他數位；三情境在 AI 單價侵蝕與注意力分流上不同；其餘四分部不分情境。"},
    {"type": "table", "caption": "分部營收推導（情境 B；十億日圓；含分部間）：Digital 之下為家庭用遊戲與網路內容及其他數位（命題子列）；加總加 Adjustments＝合併營收", "head": head,
     "rows": [rowx(R["B"][k]) for k in ("hs", "nd", "r_d", "r_t", "r_v", "r_a", "r_o", "r_adj", "rev")]},
    {"type": "table", "caption": "單位經濟（情境 B）：家庭用遊戲銷售本數（百萬本）與平均單價（日圓）", "head": head,
     "rows": [rowx(R["B"][k]) for k in ("hu", "hasp")]},
    {"type": "table", "caption": "AI 淨效果（情境 B；十億日圓）：開發成本（無 AI 與扣節省）、節省、單價侵蝕與注意力分流損失、推論成本", "head": head,
     "rows": [rowx(R["B"][k]) for k in ("dev0", "dev", "sav", "ero", "inf", "ain")]},
    {"type": "table", "caption": "分部利益（情境 B；十億日圓）：利益率 × 分部營收；Digital 另加 AI 淨效果", "head": head,
     "rows": [rowx(R["B"][k]) for k in ("pf_d", "pf_t", "pf_v", "pf_a", "pf_o", "pf_adj", "oi")]},
    {"type": "table", "caption": "情境驅動（三情境並排，進加權目標價）", "head": [f"@In!{c}{rm['SCN_H']}" for c in "BDEF"],
     "rowgen": {"sheet": "In", "rows": f"{rm['SCN_H'] + 1}-{rm['SCN_H'] + 5}", "cols": ["B", "D", "E", "F"], "fmts": ["", "n3", "n3", "n3"]}},
    {"type": "table", "caption": "單一參數區間（基準進主模型；敏感度低／高只用於敏感度頁、不進目標價）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[f"@In!B{r}", f"@In!D{r}|g", f"@In!E{r}|g", f"@In!F{r}|g", f"@In!G{r}|tag"] for k, r in INR.items()
              if wb["In"].cell(r, 4).value is not None and not k.endswith(("_A", "_B", "_C"))]}]},
  {"id": "recon", "title": "對帳：指引、共識、分部與單位經濟", "blocks": [
    {"type": "table", "caption": "合併層：模型 vs 公司指引（Interested-party）、上半期實績與共識", "head": ["項目", "模型情境 B", "對照值", "差", "說明"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['r27']}-{RCR['e27']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n1", "n1", "sp1", ""],
                "row_fmt": {str(RCR[k]): {"B": "p1", "C": "p1", "D": "n1"} for k in ("m27", "h2m")}}},
    {"type": "table", "caption": "分部：FY2027 上半期實績 vs 模型", "head": ["分部", "上半期實績", "上半期年增", "模型 FY2027E", "隱含下半期", "隱含下半期年增", "FY2026 實績", "FY2026 上半期", "公司 FY2027 指引"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['h1t']}-{RCR['h1sum']}", "cols": list("ABCDEFGHI"), "fmts": ["", "n1", "p1", "n1", "n1", "p1", "n1", "n1", "n1"]}},
    {"type": "table", "caption": "分部利益率：最近四季（模型基準）vs FY2026 vs 上半期 FY2027 vs 公司指引", "head": ["分部", "模型基準", "FY2026 實績", "上半期 FY2027", "公司 FY2027 指引", "說明"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['mt']}-{RCR['mo']}", "cols": list("ABCDEF"), "fmts": ["", "p1", "p1", "p1", "p1", ""]}},
    {"type": "table", "caption": "命題單位經濟（Digital；家庭用遊戲本數、單價、成本與 AI 淨效果）", "head": ["項目", "情境 A", "情境 B", "情境 C", "說明"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['uhu26']}-{RCR['uaishare']}", "cols": list("ABCDE"), "fmts": ["", "n1", "n1", "n1", ""],
                "row_fmt": {str(RCR["uinfr"]): {c: "p2" for c in "BCD"}, str(RCR["uaishare"]): {c: "p1" for c in "BCD"}, str(RCR["uinf30"]): {c: "n3" for c in "BCD"}, str(RCR["uasp30"]): {c: "n0" for c in "BCD"}, str(RCR["uhu26"]): {c: "n2" for c in "BCD"}, str(RCR["uhu27"]): {c: "n2" for c in "BCD"}, str(RCR["uhu30"]): {c: "n2" for c in "BCD"}}}}]},
  {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "h3", "text": "本版要點"}, {"type": "note", "parts": [f"@README!A{RDR['ver']}"]},
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期（資料截止日、成品日、股價基準日）", f"@README!A{RDR['a1']}"], ["build_id", f"@Sens!D{SEM['BID']}"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"], ["Tokenomics 快照", "@Sources!B2"]]},
    {"type": "h3", "text": "資料與口徑"}, {"type": "list", "items": ["@In!A2", "@Sources!B3", "@Sources!B4"]},
    {"type": "h3", "text": "市場資料日期、失效條件與承重假設"},
    {"type": "list", "items": [f"@README!A{RDR[k]}" for k in ("md1", "rm1", "rm2", "sotp", "diag", "f1", "f2", "f3", "l1", "l2", "l3", "l4", "unit", "na1", "na2", "na3", "na4")]},
    {"type": "table", "caption": "風險登錄", "head": ["風險", "是否建模", "理由", "觀察指標"], "rowgen": {"sheet": "README", "rows": f"{rm['RISK_HDR'] + 1}-{rm['RISK_HDR'] + 6}", "cols": list("ABCD")}},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "list", "items": [f"@README!A{RDR['nf']}"]}]}]}
json.dump(cfg, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok")
