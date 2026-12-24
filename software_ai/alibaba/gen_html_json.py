# 由 build_alibaba.py 的列號對照（ROWMAP）產生 software_ai/alibaba/html.json（版面規格 v1.3；列號隨模型變動，勿手改 html.json）。
# 用法：python3 software_ai/alibaba/gen_html_json.py <成品 xlsx> <rowmap.json> software_ai/alibaba/html.json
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
    m = {"name": name, "fmt": fmt, "rows": {s: rng("PL", PR[s][key]) for s in "ABC"}}
    if chart: m["chart"] = True
    return m


def scn_table(keys):
    return {"type": "table", "caption": "AI 淨效果與其組成（三情境 FY2032E；百萬人民幣）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
            "rows": [[f"@PL!A{PB[k]}"] + [f"@PL!L{PR[s][k]}|n1" for s in "ABC"] for k in keys]}


std_keys = ["rev", "yoy", "cogs", "gp", "gm", "opx", "oi", "opm", "oth", "pti", "tax", "ni", "nia", "nm", "eps"]


def row_std(k):
    r = IX[k]
    u = wb["PL"].cell(r, 2).value
    f = "p1" if u == "%" else ("n0" if k == "eps" else "n1")
    return [f"@PL!A{r}"] + [f"@PL!{c}{r}|{f}" for c in C]


head_std = [f"@PL!A{STDH}"] + [f"@PL!{c}{STDH}" for c in C]
cfg = {
    "company": "阿里巴巴集團", "ticker": "9988", "layout": "v1.3", "wide_text": True,
    "thesis": "@README!A3",
    "question": "阿里雲的 AI 收入成長，能否撐得起大幅拉高的資本支出（折舊被吸收、雲端回本比上升），以及電商利益率能否隨即時零售減虧回升",
    "scenarios": [{"key": "A", "name": "情境 A（雲成長接近管理層目標、AI 應用轉盈、補貼戰收斂）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（雲成長放緩、AI 應用長期虧損、補貼戰延續）"}],
    "hero": {"rec": vv("rec"), "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                                       [f"@Val!A{VR['tpdcf']}", vv("tpdcf", "B", "n2"), ["上檔空間 ", f"@Val!B{VR['tpdcf']}/@Val!B{VR['px']}-1|sp1"] if False else ""],
                                       [f"@Val!A{VR['px']}", vv("px", "B", "n2"), ""]],
             "note": ["@README!A11"]},
    "sections": [],
}
_dir = [{"type": "note", "parts": ["@README!A51"]}] if wb["README"]["A51"].value else []   # 方向未定：兩讀數評等不同級距時，並列與成立條件置頂（G14 第 7 節）
YC = "FGHIJKL"   # FY2027E–FY2033E（新分部口徑從 FY2027E 起）
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": _dir + [
    {"type": "note", "parts": ["@README!A5"]},
    {"type": "theme", "title": "營收（百萬人民幣，依報告分部堆疊）與營業利益率：FY2027E–FY2033E（情境 B）", "x": f"@PL!F{HR}:L{HR}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": f"@PL!F{PB['rev']}:L{PB['rev']}",
     "bars": [{"name": [f"@PL!A{PB['ecg']}"], "y": f"@PL!F{PB['ecg']}:L{PB['ecg']}", "color": "#6fa8dc"},
              {"name": [f"@PL!A{PB['cloud']}"], "y": f"@PL!F{PB['cloud']}:L{PB['cloud']}", "color": "#0b7a80"},
              {"name": [f"@PL!A{PB['ail']}"], "y": f"@PL!F{PB['ail']}:L{PB['ail']}", "color": "#c29a2b"},
              {"name": [f"@PL!A{PB['oth']}"], "y": f"@PL!F{PB['oth']}:L{PB['oth']}", "color": "#9e9e9e"}],
     "lines": [{"name": [f"@PL!A{PB['om']}"], "y": f"@PL!F{PB['om']}:L{PB['om']}", "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝四個報告分部營收（電商集團、AI 雲與算力服務、AI 實驗室與應用、所有其他；未分配與分部間抵銷未畫出，總額標在柱頂）；折線＝營業利益率（右軸）。FY2027E 為上半年實績加下半年預測，其後為情境 B。公司只重編前一年同季，FY2026A 以前沒有新口徑分部。"},
    {"type": "h3", "text": "命題與核心問題"},
    {"type": "list", "items": ["@README!A3", "@README!A4"]},
    {"type": "theme", "title": "雲端：AI 雲營收（長條，百萬人民幣）與雲端 EBITA 利益率、資本支出（情境 B）", "x": f"@PL!F{HR}:L{HR}", "fmt": "n0", "fmt_r": "p0", "stack": False, "pad": 1.3,
     "bars": [{"name": [f"@PL!A{PB['cloud']}"], "y": f"@PL!F{PB['cloud']}:L{PB['cloud']}", "color": "#0b7a80"},
              {"name": [f"@PL!A{PB['cx_cl']}"], "y": f"@PL!F{PB['cx_cl']}:L{PB['cx_cl']}", "color": "#d9a08f"},
              {"name": [f"@PL!A{PB['dep_cl']}"], "y": f"@PL!F{PB['dep_cl']}:L{PB['dep_cl']}", "color": "#9e9e9e"}],
     "lines": [{"name": [f"@PL!A{PB['m_cl']}"], "y": f"@PL!F{PB['m_cl']}:L{PB['m_cl']}", "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "核心問題的三個量：雲營收、雲端資本支出、雲端折舊；折線為雲端 EBITDA 利益率（右軸；雲端 EBITA＝雲營收 x 此利益率 − 雲端折舊）。雲端占資本支出比例 cl_sh 為 Assumed（公司未揭露）。"},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [f"@README!A{r}" for r in (6, 7, 8, 9, 10)]},
    {"type": "h3", "text": "情境分化依據"},
    {"type": "note", "parts": ["@README!A13"]}]}
valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "四個目標價與現價（港元／股；豎線＝現價）", "fmt": "n2",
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
    {"type": "table", "caption": "DCF 彙總（三情境；百萬人民幣，每股值標明人民幣或港元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['pvx']}-{VR['dcf12']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n1", "n1", "n1"],
                "row_fmt": {str(VR["tvsh"]): {c: "p1" for c in "BCD"}, str(VR["shr"]): {c: "n2" for c in "BCD"}, str(VR["shv"]): {c: "n2" for c in "BCD"}, str(VR["shvf"]): {c: "n2" for c in "BCD"}, str(VR["nonop_ps"]): {c: "n2" for c in "BCD"}, str(VR["dcf12"]): {c: "n2" for c in "BCD"}}}},
    {"type": "note", "parts": ["@README!A44"]}, {"type": "note", "parts": ["@README!A45"]},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("ps_med", "n2"), ("rel", "n2"), ("ps_x", "n2"), ("ttm_el", "n2"))]},
    {"type": "table", "caption": "Comparable 主腿：同業中位 P/S 乘相對倍數乘 TTM 營收（市值口徑，不扣非控制權益；百萬人民幣；每股為港元）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['ttm_t']}-{VR['ps_ps']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n1", "n1", "n1"],
                "row_fmt": {str(VR["ps_eq"]): {c: "n0" for c in "BCD"}, str(VR["ps_ps"]): {c: "n2" for c in "BCD"}}}},
    {"type": "table", "caption": "同業逐家：P/S 主腿（TTM 營收口徑，現價日口徑；資料日與逾期旗標）", "head": ["同業", "P/S（TTM）", "P/S 資料日", "會計準則與計價", "逾期", "群組", "TTM 營收季末"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['peh'] + 1}-{VR['peer_end']}", "cols": list("ABCDEFG"), "fmts": ["", "n2", "date", "", "", "", ""]}},
    {"type": "table", "caption": "本公司現行倍數與 DCF／Comparable 落差分解（情境 B）", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("own_ps", "n2"), ("own_ratio", "n2"), ("own_rerate", "sp1"), ("own_pe", "n1"), ("rm_geo", "n2"), ("rm_ps", "n2"), ("rm_psg", "n2"), ("rm_g", "n2"), ("rm_cg", "p1"), ("rm_pg", "p1"), ("rm_div", "p0"), ("gp_gap", "n2"), ("gp_sbc", "n2"), ("gp_lev", "n2"), ("gp_rerate", "n2"), ("gp_mult", "n2"), ("gp_time", "n2"), ("gp_chk", "n2"), ("gp_dcfmult", "n2"))]},
    {"type": "table", "caption": "情境目標價與收支關卡", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("t_A", "n2"), ("t_B", "n2"), ("t_C", "n2"), ("wsum", "p0"), ("per", "n1"), ("gate_A", "n0"), ("gate_B", "n0"), ("gate_C", "n0"))]}]}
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
    {"type": "note", "parts": ["損益表採 US GAAP 口徑（實績年）；預測年營業利益＝經調整 EBITA − 股份薪酬 − 無形資產攤銷。", f"@PL!A{rm['STD_NOTE']}"]},
    {"type": "theme", "title": "營收（百萬人民幣）與毛利率、營業利益率、淨利率：FY2024A–FY2033E（情境 B）", "x": f"@PL!C{STDH}:L{STDH}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.6,
     "bars": [{"name": [f"@PL!A{IX['rev']}"], "y": f"@PL!C{IX['rev']}:L{IX['rev']}", "color": "#6fc7cb"}],
     "lines": [{"name": [f"@PL!A{IX['gm']}"], "y": f"@PL!C{IX['gm']}:L{IX['gm']}", "axis": "r", "color": "#0b7a80", "labels": True},
               {"name": [f"@PL!A{IX['opm']}"], "y": f"@PL!C{IX['opm']}:L{IX['opm']}", "axis": "r", "color": "#c29a2b"},
               {"name": [f"@PL!A{IX['nm']}"], "y": f"@PL!C{IX['nm']}:L{IX['nm']}", "axis": "r", "color": "#6f6bae", "dash": True}],
     "caption": "長條＝營收；三條線＝毛利率、營業利益率、淨利率（右軸）。FY2026A 營業利益率低，主因即時零售補貼（銷售及市場費用）；FY2027E 淨利含上半年投資市值利得。預測期營業利益由分部經調整 EBITA 加總，雲端扣隨資本支出滾動的折舊。"},
    {"type": "table", "caption": "標準損益表（US GAAP；百萬人民幣，EPS 為人民幣）：FY2024A–FY2026A 實績、FY2027E（上半年實績＋下半年預測）–FY2033E 情境 B", "head": head_std,
     "rows": [row_std(k) for k in std_keys] + [[f"@PL!A{RID[k]}"] + [f"@PL!{c}{RID[k]}|p1" for c in C] for k in ("r_rev", "r_gm", "r_opm", "r_nm", "r_niy")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線）", "years": f"@PL!F{HR}:L{HR}",
     "metrics": [met("合併營收（百萬人民幣）", "rev", "n0", True), met("經調整 EBITA（百萬人民幣）", "ebita", "n0", True), met("營業利益（百萬人民幣）", "oi", "n0", True), met("營業利益率", "om", "p1"), met("EPS（人民幣）", "eps", "n2", True),
                 met("AI 淨效果：EBITA 層（百萬人民幣）", "ai_net", "n1", True)]},
    {"type": "table", "caption": "分部對帳（差額應為零）", "head": ["項目", "最大絕對差（百萬人民幣）"],
     "rowgen": {"sheet": "PL", "rows": f"{rm['PLSUM'] + 1}-{rm['PLSUM'] + 6}", "cols": ["A", "C"], "fmts": ["", "n3"]}}]}
pct = {"m_ecg", "m_cl", "om"}
SEGK = ("cne", "qc", "intl", "ws", "ecg", "cloud", "ail", "oth", "unal", "elim", "rev", "chk_seg", "chk_sub", "m_ecg", "e_ecg", "m_cl", "e_cloud", "e_ail", "e_oth", "e_ue", "ebita")
rf_ = {str(PB[k]): {c: ("p1" if k in pct else "n1") for c in C} for k in SEGK}
SG = rm["SGR"]
drivers = {"id": "drivers", "title": "驅動因子：分部營收與利益率", "blocks": [
    {"type": "note", "parts": ["@PL!A2"]},
    {"type": "table", "caption": "新口徑分部實績（百萬人民幣；公司只重編前一年同季）：四季實績、上半年年增、下半年預測與全年", "head": ["項目", "@Seg!C3", "@Seg!D3", "@Seg!E3", "@Seg!F3", "@Seg!I3", "@Seg!J3", "@Seg!K3"],
     "rows": [[f"@Seg!B{SG[k]}"] + [f"@Seg!{c}{SG[k]}|n0" for c in "CDEF"] + [f"@Seg!I{SG[k]}|sp1", f"@Seg!J{SG[k]}|n0", f"@Seg!K{SG[k]}|n0"] for k in ("cne", "qc", "intl", "ws", "ecg", "cloud", "ail", "oth", "srev", "e_ecg", "e_cloud", "e_ail", "e_oth", "e_tot")]},
    {"type": "theme", "title": "AI 雲與算力服務營收 × 情境 A／B／C（百萬人民幣）", "x": f"@PL!F{HR}:L{HR}", "fmt": "n0", "stack": False, "pad": 1.2,
     "bars": [{"name": ["情境 ", s, "：AI 雲營收"], "y": f"@PL!F{PR[s]['cloud']}:L{PR[s]['cloud']}", "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#3b3838"), ("C", "#d9a08f"))],
     "caption": "FY2027E 三情境相同（上半年實績＋下半年持平再加 h_cloud）；FY2028 起成長率由情境 FY2028 值線性走到 FY2033 值。管理層成長目標（Interested-party）見對帳一節與 README 情境分化依據。"},
    {"type": "table", "caption": "分部營收與經調整 EBITA 推導（情境 B）：子線加總＝電商集團，分部加總＝合併營收", "head": ["項目"] + [f"@PL!{c}{HR}" for c in YC],
     "rowgen": {"sheet": "PL", "rows": f"{PB['cne']}-{PB['ebita']}", "cols": ["A"] + list(YC), "fmts": [""] + ["n1"] * 7, "row_fmt": {k: {c: f for c, f in v.items() if c in YC} for k, v in rf_.items()}}},
    {"type": "table", "caption": "三情境驅動（In 頁情境驅動對照，進加權目標價）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{rm['SCN_ROWS'][k]}", f"@In!D{rm['SCN_ROWS'][k]}|{f}", f"@In!E{rm['SCN_ROWS'][k]}|{f}", f"@In!F{rm['SCN_ROWS'][k]}|{f}"] for k, f in (("scn_cg28", "p0"), ("scn_cg33", "p0"), ("scn_mc33", "p0"), ("scn_al28", "n0"), ("scn_al33", "n0"), ("scn_me28", "p1"), ("scn_me33", "p1"), ("scn_w", "p0"))]},
    {"type": "table", "caption": "單一參數區間（基準進主模型；敏感度低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[f"@In!B{INR[k]}", f"@In!D{INR[k]}|{f}", f"@In!E{INR[k]}|{f}", f"@In!F{INR[k]}|{f}", f"@In!G{INR[k]}|tag"]
              for k, f in (("h_cne", "p1"), ("h_cloud", "p1"), ("cne28", "p1"), ("cne33", "p1"), ("qc28", "p1"), ("qc33", "p1"), ("intl28", "p1"), ("ail28", "p0"), ("cl_sh", "p0"), ("mo28", "p1"), ("tax", "p1"), ("hc_l", "n2"), ("hc_u", "n2"),
                           ("beta", "n2"), ("erp", "p1"), ("g_tv", "p1"), ("rel_adj", "n2"), ("w_dcf", "p0"))]}]}
kl = {"id": "capex", "title": "AI 模組：雲端資本支出、折舊與 Tokenomics 對照", "blocks": [
    {"type": "note", "parts": ["資本支出 FY2027E＝上半年實績＋下半年假設；FY2028E 起雲端資本支出＝雲營收 x 資本密集度（由 FY2028 值線性走到 FY2033 值；FY2028 值依公司投資高峰在 2027–2028 年的說法設定），非雲端＝營收 x 非雲端占比。折舊分雲端（年限 life）與非雲端（life_nc）兩池，隨資本支出滾動。雲端回本比＝雲營收 ÷（近五年雲端資本支出 x Tokenomics 年持有成本率 IF_HoldEcon ÷ IF_CapexTotal）；Tokenomics 為美國 GPU 架構（輝達機櫃基準）口徑，套到阿里雲為 Analogy。"]},
    {"type": "theme", "title": "資本支出（長條，雲端／非雲端）與折舊合計（百萬人民幣；情境 B）", "x": f"@PL!C{HR}:L{HR}", "fmt": "n0", "stack": True, "pad": 1.2,
     "bars": [{"name": [f"@PL!A{PB['cx_cl']}"], "y": f"@PL!C{PB['cx_cl']}:L{PB['cx_cl']}", "color": "#0b7a80"},
              {"name": [f"@PL!A{PB['cx_nc']}"], "y": f"@PL!C{PB['cx_nc']}:L{PB['cx_nc']}", "color": "#9e9e9e"}],
     "lines": [{"name": [f"@PL!A{PB['da']}"], "y": f"@PL!C{PB['da']}:L{PB['da']}", "color": "#c29a2b", "labels": False}],
     "caption": "FY2024A–FY2026A 為實績（雲端與非雲端以 cl_sh 拆分，Assumed）；FY2027E 起為情境 B。折線＝折舊合計（同左軸）。"},
    {"type": "table", "caption": "資本支出、折舊與回本比（情境 B）", "head": ["項目"] + [f"@PL!{c}{HR}" for c in YC],
     "rows": [[f"@PL!A{PB[k]}"] + [f"@PL!{c}{PB[k]}|{'n2' if k in ('cl_turn', 'cl_pay') else 'n1'}" for c in YC] for k in ("capex", "cx_cl", "cx_nc", "dep_cl", "dep_nc", "da", "ebitda", "cl_ebitda", "cl_turn", "cl_pay", "ai_net")]},
    {"type": "table", "caption": "三情境：AI 淨效果與雲端（FY2033E；回本比為 FY2030E）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@Val!A{VR[k]}", f"@Val!B{VR[k]}|{f}", f"@Val!C{VR[k]}|{f}", f"@Val!D{VR[k]}|{f}"] for k, f in (("ai_B", "n0"), ("ai_net", "n0"), ("kl_B", "n0"), ("kn_B", "n2"))]},
    {"type": "kv", "items": [[f"@Val!A{VR['ai_ref']}", vv("ai_ref", "B", "n2")], ["FY2027E 雲端資本支出（百萬人民幣）", vv("ai_ref", "C", "n0")], ["FY2027E 雲端回本比", vv("ai_ref", "D", "n2")]]},
    {"type": "table", "caption": "AI 模組輸入", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[f"@In!B{INR[k]}", f"@In!D{INR[k]}|{f}", f"@In!E{INR[k]}|{f}", f"@In!F{INR[k]}|{f}", f"@In!G{INR[k]}|tag"] for k, f in (("capex_2h", "n0"), ("cxi28", "p0"), ("cxi33", "p0"), ("ncx_pct", "p1"), ("cl_sh", "p0"), ("life", "n0"), ("life_nc", "n0"), ("tk_cx", "n2"), ("tk_hold", "p1"), ("tk_turn", "n2"))]}]}
recon = {"id": "recon", "title": "對帳：公司指引、市場共識與反解", "blocks": [
    {"type": "note", "parts": ["@Recon!A2"]},
    {"type": "table", "caption": "模型情境 B 與財報後共識（FY2027 營收與 EPS；其餘未找到）", "head": ["項目", "年度", "模型情境 B", "共識", "差距", "說明"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['rev27']}-{RCR['cx28']}", "cols": list("ABCDEF"), "fmts": ["", "", "n1", "n1", "sp1", ""]}},
    {"type": "table", "caption": "公司 2030 年對外雲收入目標 vs 模型（十億美元）", "head": ["項目", "模型（情境 B）", "公司目標", "差距", "說明"],
     "rows": [[f"@Recon!A{RCR['gdv']}", f"@Recon!C{RCR['gdv']}|n1", f"@Recon!D{RCR['gdv']}|n1", f"@Recon!E{RCR['gdv']}|sp1", f"@Recon!F{RCR['gdv']}"]]},
    {"type": "table", "caption": "下半年預測年增（模型）與上半年年增（實績）；上半年占比與共識目標價", "head": ["項目", "模型下半年年增／數值", "上半年實績年增／對照", "差距", "說明"],
     "rows": [[f"@Recon!A{RCR['q4'] + i}", f"@Recon!C{RCR['q4'] + i}|p1", f"@Recon!D{RCR['q4'] + i}|p1", "", f"@Recon!F{RCR['q4'] + i}"] for i in range(1, 3)]
     + [[f"@Recon!A{RCR['h1v']}", f"@Recon!C{RCR['h1v']}|n1", "", "", f"@Recon!F{RCR['h1v']}"], [f"@Recon!A{RCR['h1v'] + 1}", f"@Recon!C{RCR['h1v'] + 1}|p1", "", "", f"@Recon!F{RCR['h1v'] + 1}"],
        [f"@Recon!A{RCR['tpc'] + 1}", f"@Recon!C{RCR['tpc'] + 1}|n2", f"@Recon!D{RCR['tpc'] + 1}|n2", f"@Recon!E{RCR['tpc'] + 1}|sp1", f"@Recon!F{RCR['tpc'] + 1}"]]},
    {"type": "table", "caption": "整本重算反解：加權目標價等於現價所需的主導變數值", "head": ["項目", "反解值", "基準", "相對基準", "說明"],
     "rows": [[f"@Recon!A{RCR['solve_key']}", f"@Recon!C{RCR['solve_key']}", "", "", f"@Recon!F{RCR['solve_key']}"], [f"@Recon!A{RCR['solve_val']}", f"@Recon!C{RCR['solve_val']}|p2", f"@Recon!D{RCR['solve_val']}|p2", f"@Recon!E{RCR['solve_val']}|sp1", f"@Recon!F{RCR['solve_val']}"],
              [f"@Recon!A{RCR['solve_chk']}", f"@Recon!C{RCR['solve_chk']}|n2", f"@Recon!D{RCR['solve_chk']}|n2", "", f"@Recon!F{RCR['solve_chk']}"]]}]}
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["build_id", f"@Sens!D{rm['SE_BID']}"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "h3", "text": "本版要點、診斷與限制"},
    {"type": "list", "items": ["@README!A2", "@README!A30", "@README!A41", "@README!A14", "@README!A15", "@README!A50", "@README!A16", "@README!A17", "@README!A46", "@README!A47", "@README!A48", "@README!A49"]},
    {"type": "h3", "text": "市場資料日期與失效條件"},
    {"type": "list", "items": ["@README!A29", "@README!A31"]},
    {"type": "table", "caption": "風險登錄", "head": ["風險", "是否建模", "理由", "觀察指標"], "rowgen": {"sheet": "README", "rows": "34-39", "cols": ["A", "B", "C", "D"]}},
    {"type": "table", "collapse": True, "summary": "展開：驅動 → 推導對照表", "head": ["頁", "輸入", "推導量", "因果方向"], "rowgen": {"sheet": "README", "rows": "20-27", "cols": ["A", "B", "C", "D"]}},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"Recon": ["A", "F"], "In": ["B", "I"], "Q": ["A"]}, "empty": "沒有標為未找到的項目。"}]}
cfg["sections"] = [thesis, valuation, sens, revdcf, pl, drivers, kl, recon, status]
json.dump(cfg, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok")
