# 由 build_recruit.py 的列號對照（ROWMAP）產生 software_ai/recruit/html.json（版面規格 v1.3；列號隨模型變動，勿手改 html.json）。
# 用法：python3 software_ai/recruit/gen_html_json.py <成品 xlsx> <rowmap.json> software_ai/recruit/html.json
import json, sys
import openpyxl

X, RM, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
rm = json.load(open(RM, encoding="utf-8"))
wb = openpyxl.load_workbook(X, data_only=True)
PR, IX, RID, VR, RVR, RCR, DR, INR = rm["PR"], rm["IX"], rm["RID"], rm["VR"], rm["RVR"], rm["RCR"], rm["DR"], rm["IN"]
HR, STDH = rm["HR"], rm["STDH"]
PB = PR["B"]
C = list("CDEFGHIJKL")
PS0, PSN = rm["PS0"], rm["PS_N"]


def vv(k, col="B", f=""):
    return f"@Val!{col}{VR[k]}" + (f"|{f}" if f else "")


def rng(sh, r, c1="F", c2="L"):
    return f"@{sh}!{c1}{r}:{c2}{r}"


SE = wb["Sens"]
case_rows = [r for r in rm["SE_ROWS"] if isinstance(SE.cell(r, 5).value, (int, float))]
sens_blocks = []
for side in ("低", "高"):
    rs = [r for r in case_rows if SE.cell(r, 3).value == side]
    big = [r for r in rs if abs(SE.cell(r, 5).value) >= 0.1]
    small = [r for r in rs if 0.0005 <= abs(SE.cell(r, 5).value) < 0.1]
    base = {"type": "tornado", "sheet": "Sens", "label_col": "A", "value_col": "E", "fmt": "sp1"}
    sens_blocks.append(dict(base, title=f"加權目標價相對基準：輸入取{side}值，變動達兩位數百分比的案例", rows=",".join(map(str, big or rs[:1]))))
    if small:
        sens_blocks.append(dict(base, title=f"加權目標價相對基準：輸入取{side}值，其餘案例", rows=",".join(map(str, small)), collapse=True,
                                summary=f"展開：輸入取{side}值，變動未達兩位數百分比的案例"))
_link = [r for r in case_rows if SE.cell(r, 3).value == "聯動"]
if _link:
    sens_blocks.append({"type": "tornado", "title": "加權目標價相對基準：價格與成本聯動、模型組合、相對倍數與成本結構案例", "sheet": "Sens", "rows": ",".join(map(str, _link)), "label_col": "A", "value_col": "E",
                        "fmt": "sp1", "summary": "展開：價格與成本聯動、模型組合案例"})
sens_blocks.append({"type": "table", "collapse": True, "summary": "展開：全部案例（含收支關卡 B、DCF 目標價與投資建議）",
                    "head": ["驅動", "設定", "方向", "加權目標價", "相對基準", "收支關卡 B", "DCF 目標價", "投資建議"],
                    "rowgen": {"sheet": "Sens", "rows": f"4-{rm['SE_END']}", "cols": ["A", "B", "C", "D", "E", "H", "I", "J"], "fmts": ["", "", "", "n2", "sp1", "n1", "n2", ""]}})
sens_blocks.append({"type": "kv", "items": [[f"@Sens!A{rm['SE_BASE']}", f"@Sens!D{rm['SE_BASE']}|n2"], ["模型狀態", f"@Sens!D{rm['SE_STATUS']}"], ["build_id", f"@Sens!D{rm['SE_BID']}"]]})


def met(name, key, fmt, chart=False):
    m = {"name": name, "fmt": fmt, "rows": {s: rng("PL", PR[s][key]) for s in "ABC"}}
    if chart: m["chart"] = True
    return m


def scn_table(keys):
    return {"type": "table", "caption": "AI 淨效果與其組成（三情境 FY2032E；十億日圓）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
            "rows": [[f"@PL!A{PB[k]}"] + [f"@PL!L{PR[s][k]}|n1" for s in "ABC"] for k in keys]}


std_keys = ["rev", "yoy", "cogs", "gp", "gm", "opx", "oi", "opm", "oth", "pti", "tax", "ni", "nm", "eps"]


def row_std(k):
    r = IX[k]
    u = wb["PL"].cell(r, 2).value
    f = "p1" if u == "%" else ("n2" if k == "eps" else "n1")
    return [f"@PL!A{r}"] + [f"@PL!{c}{r}|{f}" for c in C]


head_std = [f"@PL!A{STDH}"] + [f"@PL!{c}{STDH}" for c in C]
cfg = {
    "company": "Recruit Holdings", "ticker": "6098", "layout": "v1.3", "wide_text": True,
    "thesis": "@README!A3",
    "question": "FY2032E 的 AI 淨效果（營業利益）在三情境是否為正；基準下 AI 配對的價格增量是否足以抵銷招聘量流失與人力替代",
    "scenarios": [{"key": "A", "name": "情境 A（替代小、價格增量大）"}, {"key": "B", "name": "情境 B（基準）"}, {"key": "C", "name": "情境 C（企業與求職者 AI 代理繞過付費職缺）"}],
    "hero": {"rec": vv("rec"), "tiles": [[f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), ["上檔空間 ", vv("up", "B", "sp1")]],
                                       [f"@Val!A{VR['tpcomp']}", vv("tpcomp", "B", "n2"), ["上檔空間 ", vv("upc", "B", "sp1")]],
                                       [f"@Val!A{VR['px']}", vv("px", "B", "n2"), ""]],
             "note": ["@README!A11"]},
    "sections": [],
}
thesis = {"id": "thesis", "title": "命題與核心問題", "blocks": [
    {"type": "note", "parts": ["@README!A5"]},
    {"type": "theme", "title": "營收（十億日圓，依分部堆疊）與營業利益率：FY2023A–FY2032E（情境 B）", "x": f"@PL!C{HR}:L{HR}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.3,
     "total": f"@PL!C{PB['rev']}:L{PB['rev']}",
     "bars": [{"name": [f"@PL!A{PB['hrt']}"], "y": f"@PL!C{PB['hrt']}:L{PB['hrt']}", "color": "#0b7a80"},
              {"name": [f"@PL!A{PB['stf']}"], "y": f"@PL!C{PB['stf']}:L{PB['stf']}", "color": "#6fa8dc"},
              {"name": [f"@PL!A{PB['mmt']}"], "y": f"@PL!C{PB['mmt']}:L{PB['mmt']}", "color": "#c29a2b"}],
     "lines": [{"name": [f"@PL!A{PB['om']}"], "y": f"@PL!C{PB['om']}:L{PB['om']}", "axis": "r", "color": "#3b3838", "labels": True}],
     "caption": "堆疊＝三個官方分部（Adjustments 為分部間消除，金額小，未畫出，合計以標準損益表為準）；折線＝合併營業利益率（右軸）。FY2023A 為舊口徑（HR Solutions 仍在 MMT 內），FY2026E 起為情境 B。"},
    {"type": "h3", "text": "命題與核心問題"},
    {"type": "list", "items": ["@README!A3", "@README!A4"]},
    {"type": "h3", "text": "重點觀察"},
    {"type": "list", "ordered": True, "items": [f"@README!A{r}" for r in (6, 7, 8, 9, 10)]},
    {"type": "h3", "text": "情境分化依據"},
    {"type": "note", "parts": ["@README!A13"]}]}
valuation = {"id": "valuation", "title": "估值", "blocks": [
    {"type": "bars", "title": "三個目標價與現價（日圓；豎線＝現價）", "fmt": "n0",
     "items": [{"label": f"@Val!A{VR[k]}", "value": f"@Val!B{VR[k]}", "series": sr} for k, sr in (("tpdcf", 1), ("tpcomp", 2), ("tp", 0), ("cons", 1))],
     "ref": {"label": f"@Val!A{VR['px']}", "value": f"@Val!B{VR['px']}"}},
    {"type": "note", "parts": ["@Val!A2"]},
    {"type": "table", "caption": "結論", "head": ["項目", "數值", "說明"],
     "rows": [[f"@Val!A{VR['tpdcf']}", vv("tpdcf", "B", "n2"), f"@Val!E{VR['tpdcf']}"], [f"@Val!A{VR['tpcomp']}", vv("tpcomp", "B", "n2"), f"@Val!E{VR['tpcomp']}"],
              [f"@Val!A{VR['tp']}", vv("tp", "B", "n2"), f"@Val!E{VR['tp']}"], [f"@Val!A{VR['px']}", vv("px", "B", "n2"), f"@Val!E{VR['px']}"],
              [f"@Val!A{VR['cons']}", vv("cons", "B", "n0"), f"@Val!E{VR['cons']}"], [f"@Val!A{VR['up']}", vv("up", "B", "sp1"), ""], [f"@Val!A{VR['upc']}", vv("upc", "B", "sp1"), ""],
              [f"@Val!A{VR['tier']}", vv("tier"), f"@Val!E{VR['tier']}"], [f"@Val!A{VR['valrate']}", vv("valrate"), f"@Val!E{VR['valrate']}"], [f"@Val!A{VR['gate_chk']}", vv("gate_chk"), f"@Val!E{VR['gate_chk']}"],
              [f"@Val!A{VR['gate_in']}", vv("gate_in", "B", "n1"), f"@Val!E{VR['gate_in']}"], [f"@Val!A{VR['rec']}", vv("rec"), f"@Val!E{VR['rec']}"]]},
    {"type": "kv", "items": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("rf", "p2"), ("beta", "n2"), ("erp", "p1"), ("ke", "p2"), ("kdat", "p2"), ("wacc", "p2"), ("ronic", "p2"), ("g", "p1"))]},
    {"type": "table", "caption": "DCF 彙總（三情境；十億日圓，每股為日圓）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['pvx']}-{VR['dcf12']}", "cols": ["A", "B", "C", "D"], "fmts": ["", "n1", "n1", "n1"],
                "row_fmt": {str(VR["tvsh"]): {c: "p1" for c in "BCD"}, str(VR["shv"]): {c: "n2" for c in "BCD"}, str(VR["dcf12"]): {c: "n2" for c in "BCD"}}}},
    {"type": "table", "caption": "Comparable 主腿：分部 P/S 加總（同業中位 P/S × rel_mult × 目標時點 TTM 分部營收；十億日圓）", "head": ["分部", "情境 A", "情境 B", "情境 C", "P/S × rel_mult", "rel_mult"],
     "rowgen": {"sheet": "Val", "rows": f"{VR['pm_hrt']}-{VR['pm_ps']}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "n1", "n1", "n1", "n2", "n3"],
                "row_fmt": {str(VR["pm_ps"]): {c: "n2" for c in "BCD"}}}},
    {"type": "note", "parts": ["@README!A44"]},
    {"type": "table", "caption": "同業現價 P/S（Analogy；逾期＝價格日與現價基準日相差超過兩個交易日）", "head": ["公司", "分部", "P/S", "價格日", "逾期"],
     "rowgen": {"sheet": "Peers", "rows": f"{PS0}-{PS0 + PSN - 1}", "cols": ["A", "B", "C", "D", "E"], "fmts": ["", "", "x1", "", ""]}},
    {"type": "table", "caption": "DCF 與 Comparable 落差分解（情境 B，每股日圓）", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("g_tot", "n2"), ("g_mult", "n2"), ("g_lev", "n2"), ("g_time", "n2"), ("g_sbc", "n2"), ("g_chk", "n2"), ("g_evd", "n0"), ("g_imp", "n1"), ("g_sum", "n1"))]},
    {"type": "table", "caption": "本公司現行倍數與同業中位數（隱含重估）", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("c_ev", "n0"), ("c_eb", "n1"), ("c_mult", "n1"), ("c_ps", "n2"), ("c_psp", "n2"), ("c_ratio", "n2"), ("c_rel", "n2"), ("c_rr", "sp1"))]},
    {"type": "table", "caption": "歷史相對倍數 rel_mult：P/S 與 PSG 兩條序列讀數（relmult_hist 分組讀數，Derived；本公司序列為全公司）", "head": ["分部", "P/S 讀數", "PSG 讀數", "幾何平均（基準）", "本模型採用", "sens.low", "sens.high"],
     "rowgen": {"sheet": "Peers", "rows": f"{min(rm['RMROW'].values())}-{max(rm['RMROW'].values())}", "cols": ["A", "B", "C", "D", "Q", "L", "M"], "fmts": ["", "n2", "", "n2", "n2", "n2", "n2"]}},
    {"type": "note", "parts": ["@README!A43"]},
    {"type": "table", "caption": "DCF（股票薪酬加回）對照讀數：只作對照，不進加權目標價", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("sb_tpd", "n2"), ("sb_tp", "n2"), ("sb_dif", "n2"))] + [[f"@Recon!A{RCR['sbc_d']}", f"@Recon!E{RCR['sbc_d']}|sp2"]]},
    {"type": "table", "caption": "合理性關卡（發布前必查）", "head": ["項目", "數值", "狀態"],
     "rows": [[f"@Val!A{VR['z_dcf']}", vv("z_dcf", "B", "n2"), f"@Val!C{VR['z_dcf']}"], [f"@Val!A{VR['z_ev']}", vv("z_ev", "B", "n0"), f"@Val!C{VR['z_ev']}"], [f"@Val!A{VR['z_rec']}", vv("z_rec"), f"@Val!C{VR['z_rec']}"],
              [f"@Val!A{VR['z_rev']}", vv("z_rev", "B", "sp1"), f"@Val!C{VR['z_rev']}"], [f"@Val!A{VR['z_ebt']}", vv("z_ebt", "B", "sp1"), f"@Val!C{VR['z_ebt']}"],
              [f"@Val!A{VR['z_oi']}", vv("z_oi", "B", "sp1"), f"@Val!C{VR['z_oi']}"], [f"@Val!A{VR['z_any']}", vv("z_any"), ""]]},
    {"type": "table", "caption": "逾期核對", "head": ["項目", "資料日", "狀態"],
     "rows": [[f"@Val!A{VR[k]}", f"@Val!B{VR[k]}", f"@Val!C{VR[k]}"] for k in ("o_rf", "o_peer", "o_cons")]},
    {"type": "table", "caption": "情境目標價與收支關卡", "head": ["項目", "數值"],
     "rows": [[f"@Val!A{VR[k]}", vv(k, "B", f)] for k, f in (("t_A", "n2"), ("t_B", "n2"), ("t_C", "n2"), ("wsum", "p0"), ("per", "n1"), ("gate_A", "n0"), ("fcf_gate", "n0"), ("gate_C", "n0"))]}]}
_main = [b for b in sens_blocks if not b.get("collapse") and b["type"] == "tornado"]
sens = {"id": "sens", "title": "敏感度", "blocks": _main + [{"type": "note", "parts": ["@Sens!A2"]}] + [b for b in sens_blocks if b not in _main]}
revdcf = {"id": "revdcf", "title": "反向 DCF：現價隱含什麼", "blocks": [
    {"type": "note", "parts": ["@RevDCF!A2"]}, {"type": "note", "parts": [f"@RevDCF!A{RVR['sum']}"]},
    {"type": "table", "caption": "現金流折現法（情境 B 營收路徑）：現價隱含值與模型", "head": ["項目", "現價隱含", "模型情境 B"],
     "rows": [[f"@RevDCF!A{RVR['m1']}", f"@RevDCF!B{RVR['m1']}|p1", f"@RevDCF!B{RVR['m0']}|p1"], [f"@RevDCF!A{RVR['evr']}", f"@RevDCF!B{RVR['evr']}|n0", "—"],
              [f"@RevDCF!A{RVR['rv0']}", "—", f"@RevDCF!B{RVR['rv0']}|n0"], [f"@RevDCF!A{RVR['w0']}", "—", f"@RevDCF!B{RVR['w0']}|p2"]]},
    {"type": "table", "caption": "分部加總法：現價隱含的倍數與模型", "head": ["項目", "數值"],
     "rows": [[f"@RevDCF!A{RVR[k]}", f"@RevDCF!B{RVR[k]}|{f}"] for k, f in (("smul", "n1"), ("smod", "n1"), ("sps", "n2"))]}]}
pl = {"id": "pl", "title": "損益（標準損益表）", "blocks": [
    {"type": "note", "parts": ["損益表採 IFRS 口徑（法定口徑，非 Non-GAAP 調整後數字）。", f"@PL!A{rm['STD_NOTE']}"]},
    {"type": "theme", "title": "營收（十億日圓）與毛利率、營業利益率、淨利率：FY2023A–FY2032E（情境 B）", "x": f"@PL!C{STDH}:L{STDH}", "fmt": "n0", "fmt_r": "p0", "stack": True, "pad": 1.6,
     "bars": [{"name": [f"@PL!A{IX['rev']}"], "y": f"@PL!C{IX['rev']}:L{IX['rev']}", "color": "#6fc7cb"}],
     "lines": [{"name": [f"@PL!A{IX['gm']}"], "y": f"@PL!C{IX['gm']}:L{IX['gm']}", "axis": "r", "color": "#0b7a80", "labels": True},
               {"name": [f"@PL!A{IX['opm']}"], "y": f"@PL!C{IX['opm']}:L{IX['opm']}", "axis": "r", "color": "#c29a2b"},
               {"name": [f"@PL!A{IX['nm']}"], "y": f"@PL!C{IX['nm']}:L{IX['nm']}", "axis": "r", "color": "#6f6bae", "dash": True}],
     "caption": "長條＝營收；三條線＝毛利率、營業利益率、淨利率（右軸，IFRS）。預測期利益率擴張來自 HR Technology 成本近乎持平（美元計）。"},
    {"type": "table", "caption": "標準損益表（IFRS；十億日圓，EPS 為日圓）：FY2023A–FY2025A 實績、FY2026E–FY2032E 情境 B", "head": head_std,
     "rows": [row_std(k) for k in std_keys] + [{"sub": "比率"}] + [[f"@PL!A{RID[k]}"] + [f"@PL!{c}{RID[k]}|p1" for c in C] for k in ("r_rev", "r_gm", "r_opm", "r_nm", "r_niy")]},
    {"type": "pl", "collapse": True, "summary": "展開：三情境損益（A／B／C 並列，含折線）", "years": f"@PL!F{HR}:L{HR}",
     "metrics": [met("合併營收（十億日圓）", "rev", "n0", True), met("合併 EBITDA+S（十億日圓）", "ebs", "n0", True), met("營業利益（十億日圓）", "oi", "n0", True), met("營業利益率", "om", "p1"),
                 met("EPS（日圓）", "eps", "n2", True), met("AI 淨效果：營業利益（十億日圓）", "ai_oi", "n1", True)]},
    {"type": "table", "caption": "分部對帳（差額應為零；子線差來自公司以十億日圓一位小數揭露）", "head": ["項目", "最大絕對差（十億日圓）"],
     "rowgen": {"sheet": "PL", "rows": f"{rm['PLSUM'] + 1}-{rm['PLSUM'] + 9}", "cols": ["A", "C"], "fmts": ["", "n3"]}}]}
RUN = (PB["post_i"], PB["chk_sub"])
drivers = {"id": "drivers", "title": "驅動因子：分部營收推導", "blocks": [
    {"type": "note", "parts": ["@PL!A2"]},
    {"type": "theme", "title": "HR Technology 營收（百萬美元）× 情境 A／B／C", "x": f"@PL!F{HR}:L{HR}", "fmt": "n0", "stack": False, "pad": 1.2,
     "bars": [{"name": ["情境 ", s, "：HR Technology 營收（美元）"], "y": f"@PL!F{PR[s]['hrt_usd']}:L{PR[s]['hrt_usd']}", "color": c} for s, c in (("A", "#7fb8bb"), ("B", "#3b3838"), ("C", "#d9a08f"))],
     "caption": "營收＝基準（職缺指數 × ARPJ 指數；歐洲與日本以成長率）×（扣除人力替代率與爬升的侵蝕）＋ ARPJ 增量；三情境只改人力替代率與 ARPJ 增量，基礎成長相同。"},
    {"type": "table", "caption": "分部營收與 EBITDA+S 推導（情境 B；HR Technology 區域為百萬美元，其餘十億日圓）", "head": ["項目"] + [f"@PL!{c}{HR}" for c in C],
     "rowgen": {"sheet": "PL", "rows": f"{RUN[0]}-{PB['chk_br']}", "cols": ["A"] + C, "fmts": [""] + ["n1"] * 10,
                "row_fmt": {str(PB["post_i"]): {c: "n3" for c in C}, str(PB["arpj_i"]): {c: "n3" for c in C}, str(PB["ebs_m"]): {c: "p1" for c in C}, str(PB["om"]): {c: "p1" for c in C}}}},
    scn_table(["ai_inc", "ai_ero", "inf", "ai_net", "ai_oi"]),
    {"type": "table", "caption": "三情境驅動（AI 驅動並排，進加權目標價；In 頁情境驅動對照）", "head": ["項目", "情境 A", "情境 B", "情境 C"],
     "rows": [[f"@In!B{rm['SCN_ROWS'][k]}", f"@In!D{rm['SCN_ROWS'][k]}|p0", f"@In!E{rm['SCN_ROWS'][k]}|p0", f"@In!F{rm['SCN_ROWS'][k]}|p0"] for k in ("scn_rep_hrt", "scn_lift", "scn_rep_stf", "scn_rep_mmt", "scn_w")]},
    {"type": "table", "caption": "單一參數區間（基準進主模型；敏感度低／高只用於敏感度頁）", "head": ["@In!B3", "@In!D3", "@In!E3", "@In!F3", "@In!G3"],
     "rows": [[f"@In!B{INR[k]}", f"@In!D{INR[k]}|{f}", f"@In!E{INR[k]}|{f}", f"@In!F{INR[k]}|{f}", f"@In!G{INR[k]}|tag"]
              for k, f in (("post26", "p1"), ("post27", "p1"), ("arpj26", "p1"), ("arpj27", "p1"), ("arpj_shift", "p1"), ("eg26", "p1"), ("jg26", "p1"), ("stf26", "p1"), ("mmt26", "p1"), ("c_h2", "p1"), ("cg27", "p1"), ("cg32", "p1"),
                           ("m_inc", "p0"), ("m_lost", "p0"), ("stf_m", "p1"), ("mmt_m", "p1"), ("fx", "n1"), ("fx_fwd", "n1"), ("js_u0", "n1"), ("tok_chat", "n0"), ("ptok", "n3"), ("rsu_forf", "p1"), ("beta", "n2"), ("erp", "p1"), ("g_tv", "p1"),
                           ("rel_hrt", "n2"), ("rel_stf", "n2"), ("rel_mmt", "n2"), ("psm_hrt", "n2"), ("psm_stf", "n2"), ("psm_mmt", "n2"), ("w_dcf", "p0"))]}]}
recon = {"id": "recon", "title": "對帳：公司指引與市場共識", "blocks": [
    {"type": "note", "parts": ["@Recon!A2"]},
    {"type": "table", "caption": "公司指引 vs 模型情境 B（公司指引＝Interested-party）", "head": ["項目", "年度", "模型情境 B", "公司指引", "差距", "說明"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['rev']}-{RCR['eps']}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "", "n1", "n1", "sp1", ""]}},
    {"type": "table", "caption": "上半年實績占模型全年", "head": ["項目", "年度", "模型全年", "上半年實績", "上半年占全年", "說明"],
     "rowgen": {"sheet": "Recon", "rows": f"{RCR['h1_rev']}-{RCR['h1_oi']}", "cols": ["A", "B", "C", "D", "E", "F"], "fmts": ["", "", "n1", "n1", "p1", ""]}},
    {"type": "table", "caption": "反解：整本重算，使加權目標價等於現價所需的主導變數", "head": ["項目", "數值", "對照", "差距", "說明"],
     "rows": [[f"@Recon!A{RCR['sv_base']}", f"@Recon!C{RCR['sv_base']}|p2", "", "", f"@Recon!F{RCR['sv_base']}"],
              [f"@Recon!A{RCR['sv_x']}", f"@Recon!C{RCR['sv_x']}|p2", "", "", f"@Recon!F{RCR['sv_x']}"],
              [f"@Recon!A{RCR['sv_d']}", f"@Recon!C{RCR['sv_d']}|n2", "", "", ""],
              [f"@Recon!A{RCR['sv_tp']}", f"@Recon!C{RCR['sv_tp']}|n2", f"@Recon!D{RCR['sv_tp']}|n2", f"@Recon!E{RCR['sv_tp']}|sp2", f"@Recon!F{RCR['sv_tp']}"]]},
    {"type": "table", "caption": "共識", "head": ["項目", "數值", "對照", "差距", "說明"],
     "rows": [[f"@Recon!A{RCR['tpc']}", f"@Recon!C{RCR['tpc']}|n2", f"@Recon!D{RCR['tpc']}|n0", f"@Recon!E{RCR['tpc']}|sp1", f"@Recon!F{RCR['tpc']}"]]}]}
status = {"id": "status", "title": "資料狀態", "blocks": [
    {"type": "kv", "items": [["模型版本", ["$version", "（", "$date", "）"]], ["版本與日期", "@README!A1"], ["build_id", f"@Sens!D{rm['SE_BID']}"], ["來源 xlsx", "$xlsx"], ["來源 xlsx 的雜湊指紋", "$sha"]]},
    {"type": "h3", "text": "本版要點與限制"},
    {"type": "list", "items": ["@README!A2", "@README!A14", "@README!A15", "@README!A16", "@README!A17", "@README!A41", "@README!A42", "@README!A43", "@README!A44", "@README!A45"]},
    {"type": "h3", "text": "本次產業的單位經濟原型"},
    {"type": "list", "items": [f"@README!A{r}" for r in range(48, 48 + rm["PROTO_N"])]},
    {"type": "h3", "text": "市場資料日期與失效條件"},
    {"type": "list", "items": ["@README!A30", "@README!A32"]},
    {"type": "table", "caption": "風險登錄", "head": ["風險", "是否建模", "理由", "觀察指標"], "rowgen": {"sheet": "README", "rows": "35-40", "cols": ["A", "B", "C", "D"]}},
    {"type": "table", "collapse": True, "summary": "展開：驅動 → 推導對照表", "head": ["頁", "輸入", "推導量", "因果方向"], "rowgen": {"sheet": "README", "rows": "20-27", "cols": ["A", "B", "C", "D"]}},
    {"type": "h3", "text": "「未找到」清單"},
    {"type": "scan", "needle": "未找到", "collapse": True, "summary": "展開：標為「未找到」的項目", "sheets": {"Recon": ["A", "F"], "In": ["B", "H", "I"]}, "empty": "沒有標為未找到的項目。"}]}
cfg["sections"] = [thesis, valuation, sens, revdcf, pl, drivers, recon, status]
json.dump(cfg, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok")
