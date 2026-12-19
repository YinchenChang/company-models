# 由 build_tcs.py 的列號對照（rowmap.json）產生 html.json（列號隨模型變動，勿手改 html.json）。
# 用法：python3 gen_html_json.py <成品 xlsx> <rowmap.json> html.json
import json, sys, openpyxl
X, RM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
rm = json.load(open(RM, encoding="utf-8"))
wb = openpyxl.load_workbook(X, data_only=True)
IR, SR, PR, STR, SPR, VR, DR, RV, RCR = (rm[k] for k in ("IR", "SR", "PR", "STR", "SPR", "VR", "DR", "RV", "RCR"))
SB = SR["B"]; PHDR = 5; HDRB = SB["hdr"]
def yrs(sh, r, c1="C", c2="K"): return f"@{sh}!{c1}{r}:{c2}{r}"
rec_r = VR["rec"]
tornL, tornH = [], []
for r in rm["SE_ROWS"]:
    side = wb["Sens"].cell(r, 3).value; v = wb["Sens"].cell(r, 5).value
    if isinstance(v, (int, float)) and abs(v) >= 0.001:
        if side == "低": tornL.append(r)
        elif side == "高": tornH.append(r)
YC6 = "FGHIJK"
cfg = {
 "company": "TCS（Tata Consultancy Services）", "ticker": "TCS", "thesis": "@README!A3",
 "question": "AI 讓每個專案需要的人力變少，按人力計價的離岸交付營收被侵蝕；AI 新專案與資料中心等新業務能補回多少，現價又隱含多高的成長與利潤率",
 "scenarios": [{"key": "A", "name": "情境 A（自動化低、價格保留高、新專案多）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（自動化高、價格保留低、新專案少）"}],
 "wide_text": True, "layout": "v1.3",
 "hero": {"rec": f"@Val!B{rec_r}", "tiles": [[f"@Val!A{VR['tp']}", f"@Val!B{VR['tp']}|n2", ["上檔空間 ", f"@Val!B{VR['up']}|sp1"]], [f"@Val!A{VR['tp_ref']}", f"@Val!B{VR['tp_ref']}|n2", ["上檔空間 ", f"@Val!C{VR['tp_ref']}|sp1"]], [f"@Val!A{VR['px']}", f"@Val!B{VR['px']}|n2", ""]],
          "note": ["@README!A13"]},
 "sections": [
  {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "note", "parts": ["@README!A5"]},
    {"type": "theme", "title": "營收（INR crore，依官方分部堆疊）：FY2027E–FY2032E（情境 B）", "x": f"@Seg!F{HDRB}:K{HDRB}", "fmt": "n0", "stack": True, "pad": 1.15, "total": f"@Seg!F{SB['rev']}:K{SB['rev']}",
     "bars": [{"name": [f"@Seg!A{SB[k]}"], "y": f"@Seg!F{SB[k]}:K{SB[k]}", "color": c} for k, c in (("seg_bfsi", "#6fa8dc"), ("seg_mfg", "#c29a2b"), ("seg_cons", "#0b7a80"), ("seg_cmt", "#b4472f"), ("seg_lsh", "#7fb8bb"), ("seg_oth", "#9e9e9e"))],
     "caption": "堆疊＝六個官方報告分部（BFSI、Manufacturing、Consumer Business、Communication, Media and Technology、Life Sciences and Healthcare、Others；Ind AS 營運分部附註）；單位為 INR crore（千萬盧比）。"},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [f"@README!A{r}" for r in range(6, 11)]},
    {"type": "h3", "text": "本版要點"},
    {"type": "list", "items": [f"@README!A{r}" for r in range(15, 20)]}]},
  {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "目標價與現價（盧比；豎線＝現價）", "fmt": "n2",
     "items": [{"label": f"@Val!A{VR[k]}", "value": f"@Val!B{VR[k]}", "series": sr} for k, sr in (("dcf_tp", 1), ("comp_tp", 2), ("tp", 0))],
     "ref": {"label": f"@Val!A{VR['px']}", "value": f"@Val!B{VR['px']}"}},
    {"type": "note", "parts": [f"@Val!A{VR['intro']}"]}, {"type": "note", "parts": [f"@Val!A{VR['hint']}"]},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", f"@Val!B{VR[k]}|{f}"] for k, f in (("ke", "p2"), ("kdat", "p2"), ("wacc", "p2"), ("ronic", "p2"), ("g", "p2"))]},
    {"type": "table", "caption": "結論（情境加權）", "head": ["項目", "數值"], "rowgen": {"sheet": "Val", "rows": f"{VR['dcf_tp']}-{VR['rec']}", "cols": ["A", "B"], "fmts": ["", "n2"], "row_fmt": {str(VR['up']): {"B": "sp1"}, str(VR['valr']): {"B": ""}, str(VR['gate']): {"B": "n0"}, str(VR['rec']): {"B": ""}}}},
    {"type": "table", "caption": "DCF 彙總（三情境）", "head": ["項目", "情境 A", "情境 B", "情境 C"], "rowgen": {"sheet": "Val", "rows": f"{VR['pvx']}-{VR['tvsh']}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1"], "row_fmt": {str(VR['tvsh']): {c: "p1" for c in "CDE"}, str(VR['vps0']): {c: "n2" for c in "CDE"}, str(VR['dcf12']): {c: "n2" for c in "CDE"}}}},
    {"type": "table", "caption": "Comparable（P/S 主腿）與情境加權", "head": ["項目", "情境 A", "情境 B", "情境 C"], "rowgen": {"sheet": "Val", "rows": f"{VR['ttm_rev']}-{VR['comp12']},{VR['wb']}-{VR['wc']}", "cols": ["A", "C", "D", "E"], "fmts": ["", "n1", "n1", "n1"], "row_fmt": {str(VR['mult']): {c: "x2" for c in "CDE"}, str(VR['comp12']): {c: "n2" for c in "CDE"}, str(VR['wb']): {c: "n2" for c in "CDE"}, str(VR['wc']): {c: "sp1" for c in "CDE"}}}},
    {"type": "table", "caption": "DCF 與 Comparable 落差分解、現行倍數對同業", "head": ["項目", "數值"], "rowgen": {"sheet": "Val", "rows": f"{VR['gap']}-{VR['gap_sum']},{VR['own_ev']}-{VR['rerate']}", "cols": ["A", "B"], "fmts": ["", "n2"], "row_fmt": {str(VR['own_ev']): {"B": "n0"}, str(VR['own_ps']): {"B": "x2"}, str(VR['own_ratio']): {"B": "n2"}, str(VR['rerate']): {"B": "sp1"}}}},
    {"type": "table", "caption": "股票薪酬加回 DCF 對照讀數（只作對照，不進加權目標價）", "head": ["項目", "加權", "情境 A", "情境 B", "情境 C"], "rowgen": {"sheet": "Val", "rows": f"{VR['sbc_pv']}-{VR['sbc_w']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "n1", "n1", "n1"],
      "row_fmt": {str(VR['sbc_vps']): {c: "n2" for c in "CDE"}, str(VR['sbc_dcf12']): {c: "n2" for c in "BCDE"}, str(VR['sbc_cmp']): {"B": "sp1"}, str(VR['sbc_w']): {"B": "n2", "C": "sp1"}}}},
    {"type": "note", "parts": [f"@Val!A{VR['sbc_note']}"]},
    {"type": "table", "collapse": True, "summary": "展開：同業倍數（含日期與逾期旗標）與淨現金", "head": ["項目", "數值", "日期", "準則與租賃", "旗標"], "rowgen": {"sheet": "Val", "rows": f"{VR['cashx']}-{VR['sh']},{VR['ps1']}-{VR['stale_rf']}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "n2", "", "", ""]}}]},
  {"id": "sens", "title": "敏感度", "blocks": [
    {"type": "tornado", "title": "加權目標價相對基準：輸入取低值（一次改一個，整本重算）", "sheet": "Sens", "rows": ",".join(map(str, tornL)), "label_col": "A", "value_col": "E", "fmt": "sp1"},
    {"type": "tornado", "title": "加權目標價相對基準：輸入取高值（一次改一個，整本重算）", "sheet": "Sens", "rows": ",".join(map(str, tornH)), "label_col": "A", "value_col": "E", "fmt": "sp1"},
    {"type": "note", "parts": ["@Sens!A1"]}, {"type": "note", "parts": ["@Sens!A2"]},
    {"type": "table", "collapse": True, "summary": "展開：全部案例（含聯動與模型路由案、DCF 單法與投資建議）", "head": ["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "DCF 目標價", "DCF 變動（盧比）", "投資建議"],
     "rowgen": {"sheet": "Sens", "rows": f"{rm['HDR_R']+1}-{rm['SE_END']}", "cols": list("ABCDEFGHI"), "fmts": ["", "", "", "n2", "sp1", "", "n2", "n2", ""]}},
    {"type": "kv", "items": [["build_id", "@Sens!D3"], ["模型狀態", "@Sens!D4"], ["@Sens!A5", "@Sens!D5|n2"], ["@Sens!A6", "@Sens!D6|n2"]]}]},
  {"id": "revdcf", "title": "反向 DCF：現價隱含什麼", "blocks": [
    {"type": "note", "parts": ["@RevDCF!A1"]}, {"type": "note", "parts": ["@RevDCF!A2"]},
    {"type": "table", "caption": "現價隱含值與模型基準（情境 B）", "head": ["項目", "數值"], "rowgen": {"sheet": "RevDCF", "rows": f"{RV['v0']}-{RV['mult_peer']}", "cols": ["A", "B"], "fmts": ["", "n2"],
      "row_fmt": {str(RV[k]): {"B": f} for k, f in (("m_fy32", "p1"), ("m_imp", "p1"), ("scale", "n2"), ("mult_imp", "x1"), ("mult_peer", "x1"), ("gap", "n0"), ("k_m", "n0"), ("ev0", "n0"), ("ev_imp", "n0"), ("d_m", "n2"))}}}]},
  {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "note", "parts": ["@PL!A1"]}, {"type": "note", "parts": ["@PL!A2"]},
    {"type": "theme", "title": "營收（INR crore）與營業利益率：FY2024A–FY2032E（情境 B）", "x": yrs("PL", PHDR), "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.3,
     "bars": [{"name": [f"@PL!A{STR['營收']}"], "y": yrs("PL", STR["營收"]), "color": "#6fa8dc"}],
     "lines": [{"name": [f"@PL!A{STR['營業利益率']}"], "y": yrs("PL", STR["營業利益率"]), "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "長條＝營收（INR crore）；折線＝營業利益率（新聞稿口徑，未扣財務成本、不含例外項目；右軸）。FY2027E 起為情境 B。"},
    {"type": "table", "caption": "標準損益表（Ind AS 報表口徑，屬 GAAP、非 Non-GAAP；INR crore，EPS 為盧比）：FY2024A–FY2026A 實績、FY2027E–FY2032E 情境 B", "head": ["項目"] + [f"@PL!{c}{PHDR}" for c in "CDEFGHIJK"],
     "rowgen": {"sheet": "PL", "rows": f"{STR['營收']}-{STR['淨利年增率']}", "cols": ["A"] + list("CDEFGHIJK"), "fmts": [""] + ["n0"] * 9,
                "row_fmt": {**{str(STR[n]): {c: "p1" for c in "CDEFGHIJK"} for n in ("營收年增率", "毛利率", "營業利益率", "淨利率", "淨利年增率")}, str(STR[rm["EPSL"]]): {c: "n2" for c in "CDEFGHIJK"}}}},
    {"type": "note", "parts": [f"@PL!A{STR['淨利年增率']+1}"]},
    {"type": "theme", "title": "FCFF：情境 A／B／C（INR crore）", "x": f"@PL!F{PHDR}:K{PHDR}", "fmt": "n0", "stack": False, "pad": 1.2,
     "bars": [{"name": ["情境 ", s, "：FCFF"], "y": f"@PL!F{PR[s]['fcff']}:K{PR[s]['fcff']}", "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#3b3838"), ("C", "#d9a08f"))],
     "caption": "三情境的無槓桿自由現金流（INR crore；已扣租賃現金與併購現金）；情境差異來自自動化比例、價格保留率與新專案。"},
    {"type": "table", "caption": "分部營收與分部業績（情境 B；官方報告分部）", "head": ["項目"] + [f"@PL!{c}{PHDR}" for c in "CDEFGHIJK"],
     "rowgen": {"sheet": "PL", "rows": f"{min(SPR.values())}-{max(SPR.values())}", "cols": ["A"] + list("CDEFGHIJK"), "fmts": [""] + ["n0"] * 9}},
    {"type": "table", "caption": "核對（應為零）", "head": ["項目"] + [f"@PL!{c}{PHDR}" for c in "CDEFGHIJK"],
     "rowgen": {"sheet": "PL", "rows": f"{rm['CK']}-{rm['CK']+4}", "cols": ["A"] + list("CDEFGHIJK"), "fmts": [""] + ["n3"] * 9}}]},
  {"id": "drivers", "title": "驅動因子：人力、自動化與推論成本", "blocks": [
    {"type": "note", "parts": ["@Seg!A1"]}, {"type": "note", "parts": ["@Seg!A2"]},
    {"type": "theme", "title": "AI 淨效果的三個分項（情境 B；百萬美元）", "x": f"@Seg!F{HDRB}:K{HDRB}", "fmt": "n1", "stack": False, "pad": 1.2,
     "bars": [{"name": [f"@Seg!A{SB[k]}"], "y": f"@Seg!F{SB[k]}:K{SB[k]}", "color": c} for k, c in (("incr", "#0b7a80"), ("eros", "#c29a2b"), ("inf", "#b4472f"))],
     "lines": [{"name": [f"@Seg!A{SB['net']}"], "y": f"@Seg!F{SB['net']}:K{SB['net']}", "color": "#3b3838", "labels": True}],
     "caption": "長條＝新專案增量、定價侵蝕、推論成本（皆為正數）；折線＝AI 淨效果。單位百萬美元（命題模組以美元計，再乘 USDINR 換成盧比）。推論成本取 Tokenomics 市場價，占營收比例極小。"},
    {"type": "table", "caption": "營收推導（情境 B；US$M／INR crore 依列註）", "head": ["項目"] + [f"@Seg!{c}{HDRB}" for c in "EFGHIJK"],
     "rowgen": {"sheet": "Seg", "rows": f"{SB['t']}-{SB['chk1']}", "cols": ["A"] + list("EFGHIJK"), "fmts": [""] + ["n1"] * 7, "row_fmt": {str(SB["rate"]): {c: "n2" for c in "EFGHIJK"}, str(SB["cps"]): {c: "n3" for c in "EFGHIJK"}, str(SB["a"]): {c: "p1" for c in "EFGHIJK"}, str(SB["n"]): {c: "p1" for c in "EFGHIJK"}, **{str(SB[k]): {c: "p1" for c in "EFGHIJK"} for k in ("sh_bfsi", "sh_mfg", "sh_cons", "sh_cmt", "sh_lsh", "sh_oth")}, str(SB["fx"]): {c: "n2" for c in "EFGHIJK"}}}},
    {"type": "table", "caption": "情境驅動（三情境並排，進加權目標價；In 頁情境驅動對照）", "head": [f"@In!{c}{rm['SCN_H']}" for c in "BDEF"],
     "rowgen": {"sheet": "In", "rows": f"{rm['SCN_H']+1}-{rm['SCN_H']+4}", "cols": ["B", "D", "E", "F"], "fmts": ["", "p1", "p1", "p1"]}},
    {"type": "table", "caption": "單一參數區間（In 頁；基準進主模型，敏感度低／高只用於敏感度頁、不進目標價）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rowgen": {"sheet": "In", "rows": f"4-{max(v for k, v in IR.items() if not k.startswith(('a32_', 'r_', 'n32_', 'tp_w')))}", "cols": ["B", "D", "E", "F", "G"], "fmts": ["", "n3", "n3", "n3", ""]}}]},
  {"id": "recon", "title": "對帳：參照值（TCS 不給數字指引）", "blocks": [
    {"type": "note", "parts": ["@Recon!A1"]},
    {"type": "table", "caption": "參照值對照（上半年實績年化與賣方預估）", "head": ["項目", "本模型", "參照低", "參照高", "共識", "說明"], "rowgen": {"sheet": "Recon", "rows": f"{RCR['h1']+1}-{RCR['tp1']}", "cols": list("ABCDEF"), "fmts": ["", "n3", "n3", "n3", "n3", ""],
      "row_fmt": {str(RCR["g27"]): {c: "p1" for c in "BCDE"}, str(RCR["om27"]): {c: "p1" for c in "BCDE"}, str(RCR["eps27"]): {c: "n2" for c in "BCDE"}, str(RCR["eps28"]): {c: "n2" for c in "BCDE"}, str(RCR["tp1"]): {c: "n2" for c in "BCDE"}, str(RCR["rev27"]): {c: "n0" for c in "BCDE"}, str(RCR["rev28"]): {c: "n0" for c in "BCDE"}, str(RCR["usd27"]): {c: "n0" for c in "BCDE"}}}},
    {"type": "table", "caption": "反解：支持現價所需的主導變數值（整本重算）", "head": ["項目", "內容"], "rowgen": {"sheet": "Recon", "rows": f"{rm['RC_REV']}-{rm['RC_REV']+3}", "cols": ["A", "B"], "fmts": ["", "n3"]}},
    {"type": "table", "caption": "股票薪酬加回 DCF 讀數（對照）", "head": ["項目", "數值", "加回"], "rowgen": {"sheet": "Recon", "rows": f"{rm['RC_SBC']}-{rm['RC_END2']}", "cols": ["A", "B", "C"], "fmts": ["", "n2", "n2"]}},
    {"type": "table", "caption": "口徑與未找到", "head": ["項目"], "rowgen": {"sheet": "Recon", "rows": f"{rm['RC_REV']+6}-{rm['RC_END']}", "cols": ["A"], "fmts": [""]}}]},
  {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["build_id", "@Sens!D3"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"], ["Tokenomics 快照", "@Sources!B3"]]},
    {"type": "h3", "text": "市場資料日期與失效條件"},
    {"type": "list", "items": ["@README!A21", "@README!A22"]},
    {"type": "table", "caption": "風險登錄", "head": ["風險", "是否建模", "理由", "觀察指標"], "rowgen": {"sheet": "README", "rows": "25-29", "cols": list("ABCD")}},
    {"type": "table", "collapse": True, "summary": "展開：每頁的輸入、推導量與因果方向", "head": ["頁", "輸入", "推導量", "因果方向"], "rowgen": {"sheet": "README", "rows": "34-37", "cols": list("ABCD")}},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"Recon": ["A", "F"], "In": ["B"], "Q": ["A"]}, "empty": "沒有標為未找到的項目。"}]}
 ]}
json.dump(cfg, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("html.json 寫出")
