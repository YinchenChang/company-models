# 東元電機 TECO（1504.TW）個股模型 v0.1 — AI實體應用 Project（線 6 共用零組件：馬達與致動；另涉人形機器人關節模組）
# 用法：python3 physical_ai/teco/build_teco.py   → 建置、整本重算 Sens 與反解（LibreOffice 批次）、輸出 dist/ 成品、README.md、sens.json、segments.json，結尾跑各項核對
# 會計年度：曆年制（12 月決算），IFRS（台灣上市公司申報口徑）。金額：新台幣百萬元（NT$M）；股數：百萬股；EPS、股價：元。
# 結構：README、In、Hist、Q（事業群實績）、PL（三情境：命題模組（機器人關節模組）→ 事業群與子列 → 標準損益表 → 現金流）、DCF、Val、Recon、Sens、對帳、Risk、Sources。
# 多角化：機器人關節模組（實體 AI）營收未揭露、占比極低，照建整家模型；比重寫在 README、Val 與「對帳」頁。
# 台股：對外不公開目標價（HTML 不引用任何目標價儲存格）。
# 本模型適用 docs/plan/高不確定性預估工作原則.md；DCF 為本檔自寫，公式同 docs/plan/個股DCF標準規格.md。
import sys, os, json, subprocess, shutil, hashlib, tempfile, statistics
import re
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
VER = "v0.2"
DATE = "20261231"
NAME = f"{DATE}_東元電機個股模型_{VER}.xlsx"
BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
SC = ("A", "B", "C"); SCN = {"A": "樂觀", "B": "基準", "C": "保守"}
YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}   # PL：C＝FY2023 … L＝FY2032
NA = "未取得"

exec(open(os.path.join(HERE, "data_teco.py"), encoding="utf-8").read())   # 出處字串、歷史財務、In 列（資料層；與本檔同資料夾）


def nu(t):
    """含「未取得」的說明文字不放網址（HTML 自含，網址見 Sources 頁）。"""
    return re.sub(r"https?://[^\s；）)]+", "（網址見 Sources 頁）", t) if isinstance(t, str) and "未取得" in t else t


def build(path, ov=None, sens=None, rev=None, bid="{BID}"):
    ov = ov or {}
    wb = openpyxl.Workbook()
    def dn(name, ref):
        assert not re.match(r"^[A-Za-z]{1,3}[0-9]+$", name) and not re.match(r"^[RrCc][0-9]", name), name
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    def hdr(ws, row, labels):
        for j, h in enumerate(labels, 1):
            c = ws.cell(row, j, h); c.font = BOLD; c.fill = HDR
    RD = wb.active; RD.title = "README"
    IN = wb.create_sheet("In")
    IN["A1"] = "In — 輸入（藍字）。基準欄 E 進主模型；D「敏感度低」、F「敏感度高」只用於 Sens 頁（一次動一個參數，整本重算），不進目標價。金額新台幣百萬元、股數百萬股、EPS 與股價為元"
    IN["A2"] = "標記：Verified（附出處）／Interested-party（寫明是誰、誘因欄）／Analogy（寫明類比對象）／Assumed（給區間）／Derived（寫明換算）；查不到寫「未取得」"
    hdr(IN, 3, ["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源1", "來源2／說明", "來源誘因"])
    r = 4; KR = {}
    for row in ROWS:
        if row[0] == "sec":
            IN.cell(r, 1, row[1]).font = BOLD; r += 1; continue
        k, lab, u, lo, b, hi, tag, s1, s2, inc = row
        if k in ov: b = ov[k]
        IN.cell(r, 1, k); IN.cell(r, 2, lab); IN.cell(r, 3, u)
        for col, v in ((4, lo), (5, b), (6, hi)):
            if v is None: continue
            if isinstance(v, str): v = v.replace("{r}", str(r))
            c = IN.cell(r, col, v)
            if col == 5: c.font = BLUE
        IN.cell(r, 7, tag); IN.cell(r, 8, nu(s1)); IN.cell(r, 9, nu(s2)); IN.cell(r, 10, nu(inc))
        dn(k, f"In!$E${r}"); KR[k] = r; r += 1
    r += 1; IN.cell(r, 1, "情境驅動對照（純展示；修改請改上方藍字）").font = BOLD; r += 1
    hdr(IN, r, ["鍵", "驅動", "", "情境 A（樂觀）", "情境 B（基準）", "情境 C（保守）", "", "說明"]); r += 1
    for f, lab in FAM:
        IN.cell(r, 1, f + "_scn"); IN.cell(r, 2, lab)
        for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR[f + '_' + s]}")
        IN.cell(r, 8, f"引用 In 頁 {f}_A／{f}_B／{f}_C；{lab}"); r += 1
    IN.cell(r, 1, "scn_w"); IN.cell(r, 2, "情境權重")
    for j, s in enumerate(SC): IN.cell(r, 4 + j, f"=E{KR['w_' + s]}")
    IN.cell(r, 8, "引用 In 頁 w_A／w_B／w_C；合計＝1"); r += 1
    IN.column_dimensions["B"].width = 56; IN.column_dimensions["H"].width = 60

    # ---------------- Hist ----------------
    H = wb.create_sheet("Hist")
    H["A1"] = "Hist — 歷史財務（新台幣百萬元；曆年制，IFRS 合併）。FY2023–FY2025 年度實績與 2026 年前三季累計、第 3 季單季。公式只引用本頁（定義名稱 h_*）；營業利益＝毛利 − 營業費用"
    hdr(H, 2, ["項目", "FY2023", "FY2024", "FY2025", "2026 年前三季", "2026 年第 3 季", "標記", "來源"])
    HROW = {k: 3 + i for i, (k, *_r) in enumerate(HR)}
    for i, (k, lab, vals, tag, src) in enumerate(HR, 3):
        H.cell(i, 1, lab)
        for j, v in enumerate(vals):
            if v is None: v = NA
            if isinstance(v, str) and v.startswith("="): v = re.sub(r"\{(q3:)?(\w+)\}", lambda m: ("F" if m.group(1) else "BCDEF"[j]) + str(HROW[m.group(2)]), v)
            cc = H.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): cc.font = BLUE
        H.cell(i, 7, tag); H.cell(i, 8, nu(src))
        for j, sfx in enumerate(("23", "24", "25", "9m", "q3")): dn(f"h_{k}_{sfx}", f"Hist!${'BCDEF'[j]}${i}")
    hx = 3 + len(HR) + 1
    H.cell(hx, 1, "FY2022 對照：營收／歸屬母公司淨利（只用於 FY2023 年增率）")
    H.cell(hx, 2, H22[0]).font = BLUE; H.cell(hx, 3, H22[1]).font = BLUE; H.cell(hx, 7, "Verified"); H.cell(hx, 8, H22[2])
    dn("h_rev_22", f"Hist!$B${hx}"); dn("h_ni_22", f"Hist!$C${hx}")
    for i, t in enumerate(HNOTE, hx + 2): H.cell(i, 1, t)
    H.column_dimensions["A"].width = 46

    # ---------------- Q（事業群實績） ----------------
    Q = wb.create_sheet("Q")
    Q["A1"] = QTITLE
    hdr(Q, 2, QHDR)
    nq = len(QHDR) - 4   # 數值欄數
    for i, row in enumerate(QD, 3):
        Q.cell(i, 1, row[0])
        for j, v in enumerate(row[1:1 + nq]):
            if v is None: Q.cell(i, 2 + j, NA); continue
            c = Q.cell(i, 2 + j, v)
            if isinstance(v, (int, float)): c.font = BLUE
        Q.cell(i, 2 + nq, row[1 + nq]); Q.cell(i, 3 + nq, nu(row[2 + nq])); Q.cell(i, 4 + nq, CO if row[1 + nq] == "Interested-party" else "")
    q = 3 + len(QD)
    cols = [openpyxl.utils.get_column_letter(2 + j) for j in range(nq)]
    Q.cell(q, 1, "檢查：事業群合計 − 合併營收（應為 0）")
    for c in cols: Q[f"{c}{q}"] = QCHK.replace("{c}", c)
    Q.cell(q, 2 + nq, "Derived"); Q.cell(q, 3 + nq, QCHK_NOTE); q += 2
    for t in QNOTE: Q.cell(q, 1, t); q += 1
    Q.column_dimensions["A"].width = 46

    # ---------------- PL ----------------
    P = wb.create_sheet("PL")
    P["A1"] = ("PL — 三情境：命題模組（機器人關節模組＝線 6 無框力矩馬達市場 × 模組對馬達價值倍數 × 東元份額）→ 事業群與子列 → 標準損益表（IFRS）→ 現金流"
               "（新台幣百萬元；FY2023–FY2025 實績、FY2026＝前三季實績＋第 4 季模型、FY2027 起模型）")
    PR = {}
    rr = 3
    KEYS = ["s_mcore", "s_rob", "seg_mech", "seg_powr", "seg_airc", "seg_esas", "seg_oths", "rev", "chk1", "chk2", "gr", "cogs", "gp", "gm", "opex", "opr", "op", "opm", "fin", "pbt", "tax", "cont", "nci", "ni", "nim",
            "sh", "eps", "nig", "da", "cx", "dwc", "fcff", "finc", "fcfe", "div", "fcfad", "fmkt", "robsh", "pai"]
    LAB = [f"營收：{SEGN['mech']}：既有業務（子列）", f"營收：{SEGN['mech']}：機器人關節模組（命題子列，增量）", f"營收：{SEGN['mech']}（事業群）", f"營收：{SEGN['powr']}（事業群）",
           f"營收：{SEGN['airc']}（事業群）", f"營收：{SEGN['esas']}（事業群）", f"營收：{SEGN['oths']}", "營收（合併）", "檢查：分部合計 − 合併營收", "檢查：子列合計 − 機電系統事業群", "營收年增率", "營業成本", "毛利", "毛利率",
           "營業費用", "營業費用率", "營業利益", "營業利益率", "業外收支淨額（其他收入淨額）", "稅前利益", "所得稅", "稅後淨利（含非控制權益）", "非控制權益淨利", "稅後淨利（歸屬母公司）", "淨利率",
           "加權平均股數（百萬股）", "EPS（基本，元）", "淨利年增率", "折舊與攤銷", "資本支出", "營運資金增加", "FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加）",
           "稅後業外現金收支（常態值：股利收入與利息淨額，排除評價損益）", "股東自由現金流（FCFF＋稅後業外現金收支 − 非控制權益淨利）", "發放現金股利",
           "自由現金流扣股利（收支關卡用）", "參考：線 6 無框力矩馬達市場（百萬美元；五線歸因）", "參考：機器人關節模組占合併營收", "實體 AI 相關（機器人關節模組命題子列）占合併營收"]
    SEGK = ("mech", "powr", "airc", "esas", "oths")
    for s in SC:
        P.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(P, rr + 1, ["項目", "說明"] + [f"FY{y}" for y in YRS]); b = rr + 2
        R = {k: b + i for i, k in enumerate(KEYS)}
        for i, l in enumerate(LAB): P.cell(b + i, 1, l)
        for y in YRS:
            c = COL[y]; p = COL.get(y - 1); cell = lambda k: f"{c}{R[k]}"; prev = lambda k: f"{p}{R[k]}"
            def w(k, f): P[cell(k)] = f
            segsum = "+".join(cell(f"seg_{sg}") for sg in SEGK)
            yy = str(y)[2:]; py = str(y - 1)[2:]
            if y <= 2025:
                for k, hk in (("rev", "rev"), ("cogs", "cogs"), ("gp", "gp"), ("opex", "opex"), ("op", "op"), ("fin", "nonop"), ("pbt", "pbt"), ("tax", "tax"), ("nci", "nci"), ("ni", "ni"),
                              ("eps", "eps"), ("da", "da"), ("cx", "cx"), ("div", "div"), ("seg_mech", "seg_mech"), ("seg_powr", "seg_powr"), ("seg_airc", "seg_airc"), ("seg_esas", "seg_esas"), ("seg_oths", "seg_oths")):
                    w(k, f"=h_{hk}_{yy}")
                w("s_mcore", f"={cell('seg_mech')}"); w("s_rob", 0)
                w("gm", f"={cell('gp')}/{cell('rev')}"); w("opr", f"={cell('opex')}/{cell('rev')}"); w("opm", f"={cell('op')}/{cell('rev')}")
                w("cont", f"={cell('pbt')}-{cell('tax')}"); w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", f"={cell('ni')}/{cell('eps')}")
                w("chk1", f'=IF(ISNUMBER({cell("seg_mech")}),ROUND({segsum}-{cell("rev")},1),"未取得")')
                w("chk2", f'=IF(ISNUMBER({cell("seg_mech")}),ROUND({cell("s_mcore")}+{cell("s_rob")}-{cell("seg_mech")},3),"未取得")')
                w("robsh", f"={cell('s_rob')}/{cell('rev')}"); w("pai", f"={cell('robsh')}")
                if y == 2023:
                    w("gr", f"={cell('rev')}/h_rev_22-1"); w("nig", f"={cell('ni')}/h_ni_22-1")
                else:
                    w("gr", f"={cell('rev')}/{prev('rev')}-1"); w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M\")")
                continue
            w("fmkt", f"=fmkt_fy{yy}_{s}")
            if y == 2026:
                w("rev", "=h_rev_9m+rev_q4")
                for sg in ("powr", "airc", "esas", "oths"): w(f"seg_{sg}", f"=mix_{sg}*{cell('rev')}")
                w("seg_mech", f"={cell('rev')}-{cell('seg_powr')}-{cell('seg_airc')}-{cell('seg_esas')}-{cell('seg_oths')}")
                w("s_rob", 0); w("s_mcore", f"={cell('seg_mech')}-{cell('s_rob')}")
                w("gp", "=h_gp_9m+gm_q4*rev_q4"); w("opex", "=h_opex_9m+opx_q4*rev_q4")
                w("fin", "=h_nonop_9m+nonop_q4"); w("tax", f"=h_tax_9m+tax_w*MAX(0,{cell('pbt')}-h_pbt_9m)")
                w("nci", f"=h_nci_9m+nci_r*({cell('cont')}-(h_pbt_9m-h_tax_9m))")
                w("da", "=da_est"); w("cx", "=cx_est"); w("div", "=h_dps_25*sh_v")
                w("chk1", f"=ROUND({segsum}-{cell('rev')},6)")
            else:
                per = "fy27" if y == 2027 else "fy28" if y == 2028 else "lt"
                w("s_mcore", f"={prev('s_mcore')}*(1+grme_{per}_{s}" + ("+grw_adj)" if y == 2027 else ")"))
                w("s_rob", f"={cell('fmkt')}*fx*mod_k*rshr_{s}" + (f"*ramp_fy{yy}" if y <= 2029 else ""))
                w("seg_mech", f"={cell('s_mcore')}+{cell('s_rob')}")
                w("seg_powr", f"={prev('seg_powr')}*(1+grpw_{per}_{s}" + ("+grw_adj)" if y == 2027 else ")"))
                per2 = "nr" if y <= 2028 else "lt"
                w("seg_airc", f"={prev('seg_airc')}*(1+grac_{per2}_{s})"); w("seg_esas", f"={prev('seg_esas')}*(1+gres_{per2}_{s})"); w("seg_oths", f"={prev('seg_oths')}*(1+grot_{per2}_{s})")
                w("rev", f"={segsum}"); w("chk1", f"=ROUND({segsum}-{cell('rev')},6)")
                w("gm", f"=gm_fy27_{s}+(gm_lt_{s}-gm_fy27_{s})*{(y - 2027) / 5}+gm_adj"); w("gp", f"={cell('gm')}*{cell('rev')}")
                w("opex", f"=$F{R['opex']}*(1+opx_el*({cell('rev')}/$F{R['rev']}-1))")
                w("fin", "=nonop_x"); w("tax", f"=tax_w*{cell('pbt')}"); w("nci", f"=nci_r*{cell('cont')}")
                w("da", f"=fc_da*{cell('rev')}"); w("cx", f"=fc_cx*{cell('rev')}"); w("div", f"=pay_r*{prev('ni')}")
            w("chk2", f"=ROUND({cell('s_mcore')}+{cell('s_rob')}-{cell('seg_mech')},6)")
            w("gr", f"={cell('rev')}/{prev('rev')}-1")
            w("cogs", f"={cell('rev')}-{cell('gp')}")
            if y == 2026: w("gm", f"={cell('gp')}/{cell('rev')}")
            w("opr", f"={cell('opex')}/{cell('rev')}")
            w("op", f"={cell('gp')}-{cell('opex')}"); w("opm", f"={cell('op')}/{cell('rev')}")
            w("pbt", f"={cell('op')}+{cell('fin')}"); w("cont", f"={cell('pbt')}-{cell('tax')}"); w("ni", f"={cell('cont')}-{cell('nci')}")
            w("nim", f"={cell('ni')}/{cell('rev')}"); w("sh", "=sh_v"); w("eps", f"={cell('ni')}/{cell('sh')}")
            w("nig", f"=IF({prev('ni')}>0,{cell('ni')}/{prev('ni')}-1,\"N/M（前一年為虧損）\")")
            w("dwc", f"=fc_wc*({cell('rev')}-{prev('rev')})")
            w("fcff", f"={cell('op')}*(1-tax_w)+{cell('da')}-{cell('cx')}-{cell('dwc')}")
            w("finc", f"=nonop_x*(1-tax_w)"); w("fcfe", f"={cell('fcff')}+{cell('finc')}-{cell('nci')}")
            w("fcfad", f"={cell('fcfe')}-{cell('div')}")
            w("robsh", f"={cell('s_rob')}/{cell('rev')}"); w("pai", f"={cell('robsh')}")
        for y in (2023, 2024, 2025):
            for k in ("dwc", "fcff", "finc", "fcfe", "fcfad", "fmkt"): P[f"{COL[y]}{R[k]}"] = "未建模（歷史年度）"
        P.cell(R["s_mcore"], 2, "FY2026＝事業群營收 − 命題子列；FY2027 起＝前一年 ×(1＋事業群成長率)")
        P.cell(R["s_rob"], 2, "命題模組：線 6 無框力矩馬達市場 × 匯率 × 模組對馬達價值倍數 × 東元份額 × 爬坡（FY2027–FY2029）；FY2026 以前未揭露，列 0")
        P.cell(R["seg_powr"], 2, "FY2026＝合併營收 × 占比（前三季法說占比）；FY2027 起＝前一年 ×(1＋成長率)")
        P.cell(R["rev"], 2, "FY2026＝前三季實績＋第 4 季（第 3 季 ×(1＋季增假設)）")
        P.cell(R["gp"], 2, "FY2026＝前三季毛利＋第 4 季毛利率 × 第 4 季營收；FY2027 起＝毛利率路徑 × 營收")
        P.cell(R["opex"], 2, "FY2026＝前三季＋第 4 季費用率 × 營收；FY2027 起＝FY2026 ×(1＋彈性 × 營收相對 FY2026 增幅)")
        P.cell(R["fin"], 2, "含股利收入、權益法損益、利息與處分損益；FY2027 起為常態值假設")
        P.cell(R["tax"], 2, "FY2026＝前三季實績＋第 4 季稅前 × 稅率；FY2027 起＝稅前 × 稅率")
        P.cell(R["fcff"], 2, "NOPAT＝營業利益 ×(1 − 有效稅率)；業外（股利收入等）不進 FCFF，對應的金融資產另加在股權價值")
        P.cell(R["finc"], 2, "＝業外常態值 ×(1 − 稅率)；FY2026 也用常態值（實績含未實現評價利益，非現金）")
        P.cell(R["div"], 2, "FY2026＝FY2025 盈餘每股股利 × 股數（2026 年發放）；FY2027 起＝配息率 × 前一年淨利")
        for k in ("gr", "gm", "opr", "opm", "nim", "nig", "robsh", "pai"):
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "0.0%" if k not in ("robsh", "pai") else "0.00%"
        for k in KEYS:
            if k in ("gr", "gm", "opr", "opm", "nim", "nig", "robsh", "pai", "eps", "chk1", "chk2"): continue
            for y in YRS: P[f"{COL[y]}{R[k]}"].number_format = "#,##0"
        for y in YRS: P[f"{COL[y]}{R['eps']}"].number_format = "0.00"
        PR[s] = R; rr = b + len(LAB) + 2
    P.column_dimensions["A"].width = 56; P.column_dimensions["B"].width = 30
    for s in SC:
        for k in ("rev", "op", "ni", "eps", "fcff", "fcfad"):
            dn(f"pl_{k}_{s}", f"PL!$C${PR[s][k]}:$L${PR[s][k]}")
        dn(f"pl_rob_{s}", f"PL!$C${PR[s]['s_rob']}:$L${PR[s]['s_rob']}")

    # ---------------- DCF ----------------
    D = wb.create_sheet("DCF")
    D["A1"] = (f"DCF — 標準版 FCFF（NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加），WACC 折現，評價日 {VDATE_TXT}（最近取得的資產負債表日），明確期 FY2027–FY2032（期中慣例），"
               "Stub＝FY2026 FCFF × 評價日到年底的年數；終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC) ÷ (WACC − g)")
    D["A3"] = "ke（股權成本）"; D["B3"] = "=rf+beta*(erp+crp)"; dn("ke", "DCF!$B$3")
    D["A4"] = "股權市值 E（新台幣百萬元）"; D["B4"] = "=px*sh_v"
    D["A5"] = "負債 D（有息負債＋租賃負債）"; D["B5"] = "=debt_v+lease_v"
    D["A6"] = "稅後 kd"; D["B6"] = "=kd*(1-tax_w)"
    D["A7"] = "WACC"; D["B7"] = "=(B4*ke+B5*B6)/(B4+B5)+wacc_adj"; dn("wacc", "DCF!$B$7")
    D["A8"] = "永續成長率 g＝MIN(上限, 無風險利率)＋加減"; D["B8"] = "=MIN(g_cap,rf)+g_adj"; dn("g_tv", "DCF!$B$8")
    D["A9"] = "RONIC"; D["B9"] = "=wacc+ronic_sp"; dn("ronic", "DCF!$B$9")
    D["A10"] = "淨現金與投資＝現金與短期金融資產 − 有息負債 − 租賃負債 − 非控制權益 − 應付股利 ＋ 長期投資 × 計入比例"; D["B10"] = "=cash_v-debt_v-lease_v-mi_v-divp_v+inv_k*inv_v"; dn("dcf_nc", "DCF!$B$10")
    D["A11"] = "檢查：WACC 由 In 頁輸入重算 − WACC（應為 0）"; D["B11"] = "=ROUND(((px*sh_v)*(rf+beta*(erp+crp))+(debt_v+lease_v)*kd*(1-tax_w))/((px*sh_v)+debt_v+lease_v)+wacc_adj-wacc,9)"
    for rr_ in range(3, 11): D[f"B{rr_}"].number_format = "0.00%" if rr_ in (3, 6, 7, 8, 9) else "#,##0"
    DR = {}; rr = 13
    for s in SC:
        R = PR[s]
        D.cell(rr, 1, f"情境 {s}（{SCN[s]}）").font = BOLD
        hdr(D, rr + 1, ["項目"] + [f"FY{y}" for y in range(2027, 2033)]); b = rr + 2
        rows = ["EBIT（營業利益）", "NOPAT", "＋折舊與攤銷", "− 資本支出", "− 營運資金增加", "FCFF", "檢查：各列加總 − FCFF（應為 0）", "折現年數（期中）", "折現因子", "FCFF 現值"]
        for i, l in enumerate(rows): D.cell(b + i, 1, l)
        for j, y in enumerate(range(2027, 2033)):
            c = "BCDEFG"[j]; pc = COL[y]
            D[f"{c}{b}"] = f"=PL!{pc}{R['op']}"; D[f"{c}{b+1}"] = f"={c}{b}*(1-tax_w)"
            D[f"{c}{b+2}"] = f"=PL!{pc}{R['da']}"; D[f"{c}{b+3}"] = f"=-PL!{pc}{R['cx']}"; D[f"{c}{b+4}"] = f"=-PL!{pc}{R['dwc']}"
            D[f"{c}{b+5}"] = f"=PL!{pc}{R['fcff']}"; D[f"{c}{b+6}"] = f"=ROUND(SUM({c}{b+1}:{c}{b+4})-{c}{b+5},6)"
            D[f"{c}{b+7}"] = f"=stub_frac+0.5+{j}"; D[f"{c}{b+8}"] = f"=1/(1+wacc)^{c}{b+7}"; D[f"{c}{b+9}"] = f"={c}{b+5}*{c}{b+8}"
        t = b + 11
        items = [("明確期現值合計", f"=SUM(B{b+9}:G{b+9})"),
                 ("NOPAT FY2033＝NOPAT FY2032 ×(1＋g)", f"=G{b+1}*(1+g_tv)"),
                 ("終值（FY2032 年底）", f"=B{t+1}*(1-g_tv/ronic)/(wacc-g_tv)"),
                 ("終值現值", f"=B{t+2}/(1+wacc)^(stub_frac+6)"),
                 ("企業價值 EV", f"=B{t}+B{t+3}"),
                 ("＋淨現金與投資（評價日）", "=dcf_nc"),
                 ("＋Stub 期 FCFF（FY2026 FCFF × 年數比例）", f"=PL!F{R['fcff']}*stub_frac"),
                 ("− 尚待買回金額（無公告中的買回額度；未取得）", 0),
                 ("股權價值", f"=B{t+4}+B{t+5}+B{t+6}+B{t+7}"),
                 ("每股價值（評價日）", f"=MAX(0,B{t+8})/sh_v"),
                 ("DCF 情境價值推到目標時點（×(1＋ke)^t − 期間股利）", f"=B{t+9}*(1+ke)^t_tgt-pay_r*PL!F{R['eps']}"),
                 ("終值占 EV", f"=IF(B{t+4}>0,B{t+3}/B{t+4},\"N/M\")"),
                 ("檢查：終值占 EV 是否超過 80%", f"=IF(AND(B{t+4}>0,B{t+11}<0.8),\"通過\",\"標示：超過 80% 或 EV≤0\")"),
                 ("隱含終值 EV/NOPAT 倍數", f"=B{t+2}/G{b+1}"),
                 ("終值替代法：FCFF(FY2032)×(1＋g)÷(WACC − g) 的每股價值（推到目標時點）", f"=((B{t}+G{b+5}*(1+g_tv)/(wacc-g_tv)/(1+wacc)^(stub_frac+6))+B{t+5}+B{t+6}+B{t+7})/sh_v*(1+ke)^t_tgt-pay_r*PL!F{R['eps']}")]
        for i, (l, f) in enumerate(items):
            D.cell(t + i, 1, l); D.cell(t + i, 2, f)
        DR[s] = dict(v12=t + 10, ps=t + 9, ev=t + 4, tvs=t + 11, alt=t + 14, chk=b + 6)
        dn(f"dcf_{s}", f"DCF!$B${t+10}")
        rr = t + len(items) + 2
    D.column_dimensions["A"].width = 60

    # ---------------- Val ----------------
    V = wb.create_sheet("Val")
    V["A1"] = "Val — 目標價：DCF（預設權重一半）＋ Comparable（同業前瞻 P/E 中位數 × 情境目標時點起 12 個月 EPS，其餘權重）；三情境 25／50／25；評等五級（> +50% 強力買進、> +25% 買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空）。台股：目標價不對外公開"
    hdr(V, 3, ["項目", "情境 A", "情境 B", "情境 C", "加權", "說明"])
    vr = 4
    def vrow(lab, fs, note=""):
        nonlocal vr
        V.cell(vr, 1, lab)
        for j, f in enumerate(fs): V.cell(vr, 2 + j, f)
        V.cell(vr, 5, f"=w_A*B{vr}+w_B*C{vr}+w_C*D{vr}")
        V.cell(vr, 6, note); vr += 1; return vr - 1
    r_dcf = vrow("DCF 情境價值推到目標時點", [f"=dcf_{s}" for s in SC], "DCF 頁")
    W27 = "MAX(0,DATE(2027,12,31)-tp_date)/365"
    r_ntm = vrow("目標時點起 12 個月 EPS（FY2027、FY2028 依日數加權）", [f"={W27}*PL!G{PR[s]['eps']}+(1-{W27})*PL!H{PR[s]['eps']}" for s in SC], "FY2027 占比＝（2027-12-31 − 目標時點）÷ 365，其餘為 FY2028")
    r_cu = vrow("Comparable（未調整）：同業前瞻 P/E 中位數 × 目標時點起 12 個月 EPS", [f"=pe_med*{L}{r_ntm}" for L in "BCD"],
                "倍數為往後 12 個月口徑；同業分母＝各同業在本專案個股模型情境 B 的同期間 EPS")
    r_ca = vrow("Comparable（相對倍數調整後，進加權）", [f"={L}{r_cu}*rel_k" for L in "BCD"], "相對倍數係數 1.00（未調整：缺歷史相對倍數）")
    r_tps = vrow("各情境目標價（DCF 權重 × DCF ＋ 其餘權重 × Comparable）", [f"=w_dcf*{L}{r_dcf}+(1-w_dcf)*{L}{r_ca}" for L in "BCD"])
    vr += 1
    def one(lab, f, note=""):
        nonlocal vr
        V.cell(vr, 1, lab); V.cell(vr, 2, f); V.cell(vr, 6, note); vr += 1; return vr - 1
    r_tp = one("加權目標價（元）", f"=E{r_tps}", "不對外公開（台股）"); dn("tp", f"Val!$B${r_tp}")
    r_dcft = one("DCF 目標價（情境加權）", f"=E{r_dcf}")
    r_cmpt = one("Comparable 目標價（情境加權，進加權）", f"=E{r_ca}")
    r_cons = one(CONS_LAB, "=cons_tp", "只作對照（Interested-party）")
    r_px = one("現價（In 頁 px）", "=px")
    r_up = one("上檔空間", f"=B{r_tp}/px-1"); dn("upside", f"Val!$B${r_up}")
    r_rt = one("估值評等（只看上檔空間）", f'=IF(B{r_up}>0.5,"強力買進",IF(B{r_up}>0.25,"買進",IF(B{r_up}>=-0.25,"中立",IF(B{r_up}>=-0.5,"放空","強力放空"))))')
    r_gate = vr; V.cell(vr, 1, "收支關卡：FY2026–FY2030 股東自由現金流扣股利合計（新台幣百萬元；情境 A／B／C）")
    # 補充工作單 7：跨頁範圍寫成 PL!F#:J#（結尾不得再加工作表名）
    for j, s in enumerate(SC): V.cell(vr, 2 + j, f"=SUM(PL!F{PR[s]['fcfad']}:J{PR[s]['fcfad']})").number_format = "#,##0"
    V.cell(vr, 6, "＝PL 頁 FY2026–FY2030 五格相加"); vr += 1
    r_vg = one("入不敷出判定用：情境 B 合計", f"=C{r_gate}")
    r_gchk = one("檢查：收支關卡情境 B − PL 頁 FY2026–FY2030 五格逐格相加（應為 0）", "=ROUND(C%d-(%s),6)" % (r_gate, "+".join(f"PL!{c}{PR['B']['fcfad']}" for c in "FGHIJ")))
    r_gj = one("入不敷出判定", f'=IF(B{r_vg}<0,"不通過","通過")')
    r_rec = one("投資建議", f'=IF(AND(B{r_vg}<0,OR(B{r_rt}="買進",B{r_rt}="強力買進")),"收支不足",B{r_rt})')
    r_dist = one("距最近級距邊界（百分點）", f"=MIN(ABS(B{r_up}-0.5),ABS(B{r_up}-0.25),ABS(B{r_up}+0.25),ABS(B{r_up}+0.5))*100")
    r_bnd = one("翻轉目標價：升一級／降一級", f'=IF(B{r_up}>0.5,"已在最高級",TEXT(px*(1+IF(B{r_up}>0.25,0.5,IF(B{r_up}>=-0.25,0.25,IF(B{r_up}>=-0.5,-0.25,-0.5)))),"#,##0.0"))&"／"&TEXT(px*(1+IF(B{r_up}>0.5,0.5,IF(B{r_up}>0.25,0.25,IF(B{r_up}>=-0.25,-0.25,IF(B{r_up}>=-0.5,-0.5,-9))))),"#,##0.0")', "升一級：上檔超過該級上緣；降一級：低於該級下緣")
    vr += 1
    r_a1 = one("上檔三段歸因：DCF 貢獻", f"=w_dcf*(B{r_dcft}/px-1)")
    r_a2 = one("上檔三段歸因：未調整 Comparable 貢獻", f"=(1-w_dcf)*(E{r_cu}/px-1)")
    r_a3 = one("上檔三段歸因：相對倍數調整貢獻", f"=(1-w_dcf)*(E{r_ca}-E{r_cu})/px")
    one("檢查：三段合計 − 上檔空間（應為 0）", f"=ROUND(B{r_a1}+B{r_a2}+B{r_a3}-B{r_up},9)")
    r_pd1 = one(f"期間：模型折現（評價日 {VDATE_TXT} → 目標時點，年）", "=t_tgt")
    r_pd2 = one("期間：持有（股價日 → 目標價時點，年）", "=(tp_date-px_date)/365", "上檔空間不是年化報酬")
    r_wk = one("WACC／ke／g／RONIC", '=TEXT(wacc,"0.00%")&"／"&TEXT(ke,"0.00%")&"／"&TEXT(g_tv,"0.00%")&"／"&TEXT(ronic,"0.00%")')
    r_pe = one("隱含前瞻 P/E：加權目標價 ÷ 情境 B FY2027 EPS", f"=B{r_tp}/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027 EPS")
    r_pe0 = one("現價 ÷ 情境 B FY2026 EPS", f"=px/PL!F{PR['B']['eps']}", "FY2026＝前三季實績＋第 4 季模型")
    r_pe1 = one("現價 ÷ 情境 B FY2027 EPS", f"=px/PL!G{PR['B']['eps']}", "分母：模型情境 B FY2027")
    r_pec = one("現價 ÷ 法人 FY2027 EPS 預估區間中點", "=px/cons_eps", "只作對照（Interested-party）")
    r_pe2 = one("東元現行前瞻 P/E（現價 ÷ 情境 B FY2027 EPS）÷ 同業中位數", f"=B{r_pe1}/pe_med", "只作對照")
    r_pb = one("現價 ÷ 每股淨值", "=px/(eq_v/sh_v)", "只作對照；歸屬母公司權益 ÷ 評價日股數")
    r_tvb = one("DCF 終值占 EV（情境 B）", f"=DCF!B{DR['B']['tvs']}", "超過 80% 時在報告標示")
    r_inv = one("金融資產與權益法投資（計入後）占 DCF 情境 B 股權價值", f"=inv_k*inv_v/DCF!B{DR['B']['ev'] + 4}", "長期金融資產多為上市櫃持股，計入比例為 Assumed")
    r_pai = one("實體 AI 相關（機器人關節模組命題子列）占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['pai']}", "公司未揭露機器人關節模組營收；FY2026 以前列 0（下限）")
    r_paiv = one("實體 AI 相關占估值比重（以情境 B FY2030 營收占比代；推估）", f"=PL!J{PR['B']['pai']}", "假設關節模組利益率等於全公司；DCF 與 Comparable 都用全公司單一折現率與倍數，占估值≈占營收（Assumed）")
    r_mech = one(f"{SEGN['mech']}占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['seg_mech']}/PL!F{PR['B']['rev']}")
    r_powr = one(f"{SEGN['powr']}占 FY2026 合併營收（情境 B）", f"=PL!F{PR['B']['seg_powr']}/PL!F{PR['B']['rev']}")
    for rr_ in (r_up, r_a1, r_a2, r_a3, r_tvb, r_inv, r_mech, r_powr): V[f"B{rr_}"].number_format = "0.0%"
    for rr_ in (r_pai, r_paiv): V[f"B{rr_}"].number_format = "0.00%"
    for rr_ in (r_dcf, r_cu, r_ca, r_tps):
        for L in "BCDE": V[f"{L}{rr_}"].number_format = "#,##0.0"
    for rr_ in (r_tp, r_dcft, r_cmpt): V[f"B{rr_}"].number_format = "#,##0.0"
    V.column_dimensions["A"].width = 70; V.column_dimensions["F"].width = 60
    VR = dict(tp=r_tp, dcf=r_dcft, cmp=r_cmpt, up=r_up, rt=r_rt, rec=r_rec, gate=r_gate, vg=r_vg, gchk=r_gchk, dist=r_dist, bnd=r_bnd, a1=r_a1, a2=r_a2, a3=r_a3,
              tps=r_tps, dcfr=r_dcf, cu=r_cu, ca=r_ca, pd2=r_pd2, pe=r_pe, pe0=r_pe0, pe1=r_pe1, pec=r_pec, pe2=r_pe2, gj=r_gj, cons=r_cons, wk=r_wk,
              pai=r_pai, paiv=r_paiv, mech=r_mech, powr=r_powr, pb=r_pb, tvb=r_tvb, inv=r_inv)

    # ---------------- Recon ----------------
    RC = wb.create_sheet("Recon")
    RC["A1"] = "Recon — 與公司實績、法人預估對照；反解（整本重算）"
    hdr(RC, 2, ["項目", "模型（情境 B）", "公司或法人", "差", "說明"])
    B_ = PR["B"]
    rc = recon_rows(B_)
    for i, (l, a, b_, n) in enumerate(rc, 3):
        RC.cell(i, 1, l); RC.cell(i, 2, a); RC.cell(i, 3, b_); RC.cell(i, 4, f"=B{i}-C{i}" if b_ != "未找到" else "未找到"); RC.cell(i, 5, n)
    i = 3 + len(rc) + 1
    RC.cell(i, 1, "反解（整本重算，build_teco.py 批次格點＋線性內插；常數為建置時結果）").font = BOLD; i += 1
    hdr(RC, i, ["反解目標", "鍵", "反解值", "基準值", "說明"]); i += 1
    for item in (rev or []):
        RC.cell(i, 1, item["label"]); RC.cell(i, 2, item["key"]); RC.cell(i, 3, item["val"]); RC.cell(i, 4, item["base"]); RC.cell(i, 5, item["note"]); i += 1
    RC.column_dimensions["A"].width = 60; RC.column_dimensions["E"].width = 70

    # ---------------- Sens ----------------
    SE = wb.create_sheet("Sens")
    SE["A1"] = "Sens — 一次動一個 In 頁參數（敏感度低／高），整本重算（build_teco.py 以 LibreOffice 批次重算每一案例）；結果為常數快照"
    base_tp = sens["base"]["tp"] if sens else None
    SE["A2"] = "快照基準值（加權，元）"; SE["B2"] = base_tp
    SE["C2"] = "本檔即時值（加權，元）"; SE["D2"] = "=tp"
    SE["E2"] = f"快照輸入指紋 {sens['fp'] if sens else ''}"
    SE["A3"] = "build_id"; SE["D3"] = bid
    SE["A4"] = "模型狀態"; SE["D4"] = '=IF(ABS(D2-B2)>0.005,"STALE","CURRENT")'
    hdr(SE, 6, ["驅動", "設定", "鍵", "加權目標價", "相對基準", "DCF 目標價", "DCF 相對基準", "估值評等"])
    sr = 7
    if sens:
        for cs in sens["cases"]:
            SE.cell(sr, 1, cs["drv"]); SE.cell(sr, 2, cs["set"]); SE.cell(sr, 3, cs["key"])
            SE.cell(sr, 4, cs["tp"]); SE.cell(sr, 5, cs["tp"] / base_tp - 1)
            SE.cell(sr, 6, cs["dcf"]); SE.cell(sr, 7, cs["dcf"] / sens["base"]["dcf"] - 1); SE.cell(sr, 8, cs["rt"])
            SE[f"E{sr}"].number_format = "0.0%"; SE[f"G{sr}"].number_format = "0.0%"; SE[f"D{sr}"].number_format = "#,##0.0"; SE[f"F{sr}"].number_format = "#,##0.0"
            sr += 1
    SE.cell(sr + 1, 1, SENS_NOTE)
    SE.column_dimensions["A"].width = 46; SE.column_dimensions["B"].width = 34

    # ---------------- 對帳（線層級變數） ----------------
    RE = wb.create_sheet("對帳")
    RE["A1"] = "對帳 — 本模型使用的線層級變數（讀線模型成品；與線模型不一致的自設值標明理由，不靜默改口徑）；末段為多角化說明（實體 AI 相關比重）"
    hdr(RE, 2, ["變數", "所屬線", "本模型使用值（或區間）", "單位", "口徑", "出處（檔案與儲存格）", "標記", "影響本模型哪些儲存格", "與線模型一致？"])
    rec = line_recon_rows()
    for i, row in enumerate(rec, 3):
        for j, v in enumerate(row): RE.cell(i, 1 + j, v)
    m = 3 + len(rec) + 1
    RE.cell(m, 1, "多角化說明（補充工作單第 5 點）").font = BOLD; m += 1
    RE.cell(m, 1, "實體 AI 相關（機器人關節模組）占 FY2026 合併營收"); RE.cell(m, 3, f"=Val!B{r_pai}"); RE.cell(m, 7, "Derived"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, MD_NOTE1); RE[f"C{m}"].number_format = "0.00%"; m += 1
    RE.cell(m, 1, "實體 AI 相關占 FY2030 合併營收（情境 B）"); RE.cell(m, 3, f"=PL!J{PR['B']['pai']}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "PL 頁"); RE.cell(m, 9, "命題模組輸出（份額為 Assumed）；情境 A／C 見 PL 頁"); RE[f"C{m}"].number_format = "0.00%"; m += 1
    RE.cell(m, 1, "實體 AI 相關占估值比重（推估）"); RE.cell(m, 3, f"=Val!B{r_paiv}"); RE.cell(m, 7, "Assumed"); RE.cell(m, 8, "Val 頁"); RE.cell(m, 9, "以情境 B FY2030 營收占比代；假設關節模組利益率等於全公司。區間：利益率為全公司 0.5–2 倍時，比重約為本值的 0.5–2 倍"); RE[f"C{m}"].number_format = "0.00%"; m += 1
    RE.cell(m, 1, "評等主要由哪個分部決定")
    RE.cell(m, 3, f'="{SEGN["mech"]}占 FY2026 合併營收 "&TEXT(Val!B{r_mech},"0%")&"、{SEGN["powr"]} "&TEXT(Val!B{r_powr},"0%")&"；機器人關節模組 "&TEXT(Val!B{r_pai},"0.0%")')
    RE.cell(m, 9, MD_NOTE2)
    RE.column_dimensions["A"].width = 40; RE.column_dimensions["C"].width = 30; RE.column_dimensions["F"].width = 60; RE.column_dimensions["I"].width = 50

    # ---------------- Risk ----------------
    RK = wb.create_sheet("Risk")
    RK["A1"] = "Risk — 風險登錄（未建模的尾部風險：風險、是否建模、理由、觀察指標）"
    hdr(RK, 2, ["風險", "是否建模", "理由", "觀察指標"])
    for i, row in enumerate(RISKS, 3):
        for j, v in enumerate(row): RK.cell(i, 1 + j, v)
    RK.column_dimensions["A"].width = 50; RK.column_dimensions["C"].width = 50

    # ---------------- Sources ----------------
    SO = wb.create_sheet("Sources")
    for i, s_ in enumerate(SOURCES, 1): SO.cell(i, 1, s_)

    # ---------------- README（工作表；文字由公式組字） ----------------
    RD["A1"] = f"東元電機 TECO（1504.TW）個股模型 {VER}｜build_id {bid}"
    RD["A2"] = f'="資料截止日 2026-11-29（{ASOF_TXT}）；成品日 2026-12-31；股價基準日 "&TEXT(px_date,"yyyy-mm-dd")&"（收盤 "&TEXT(px,"#,##0.00")&" 元）；目標價時點 "&TEXT(tp_date,"yyyy-mm-dd")'
    RD["A3"] = THESIS
    RD["A4"] = (f'="在{COND_TXT}、同業前瞻 P/E 中位數 "&TEXT(pe_med,"0.0")&" 倍、WACC "&TEXT(wacc,"0.0%")&" 的基準假設下：加權目標價 "&TEXT(Val!B{r_tp},"#,##0.0")&" 元（DCF "&TEXT(Val!B{r_dcft},"#,##0.0")&"、Comparable "&TEXT(Val!B{r_cmpt},"#,##0.0")&"），上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，估值評等 "&Val!B{r_rt}&"；收支關卡 "&Val!B{r_gj}&"（情境 B FY2026–FY2030 自由現金流扣股利 "&TEXT(Val!C{r_gate},"#,##0")&" 百萬元）；投資建議 "&Val!B{r_rec}')
    RD["A5"] = f'="距最近級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；翻轉目標價（升一級／降一級）"&Val!B{r_bnd}&" 元。上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")'
    RD["A6"] = FAIL_TXT
    RD["A7"] = (f'="多角化：實體 AI 相關（機器人關節模組命題子列）占 FY2026 合併營收 "&TEXT(Val!B{r_pai},"0.0%")&"（公司未揭露，列零為下限）、情境 B FY2030 占 "&TEXT(Val!B{r_paiv},"0.00%")&"，占估值比重以此代（推估）；{SEGN["mech"]}占 FY2026 合併營收 "&TEXT(Val!B{r_mech},"0%")&"、{SEGN["powr"]} "&TEXT(Val!B{r_powr},"0%")&"。{MD_TXT}"')
    RD["A8"] = (f'="命題回覆：問：{Q1_TXT}答：情境 B 的 FY2027 每股盈餘 "&TEXT(PL!G{PR["B"]["eps"]},"0.00")&" 元（法人預估區間中點 "&TEXT(cons_eps,"0.00")&" 元），現價是它的 "&TEXT(Val!B{r_pe1},"0.0")&" 倍，同業中位數 "&TEXT(pe_med,"0.0")&" 倍；上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，投資建議 "&Val!B{r_rec}&"。問：機器人關節模組有多重要？答：情境 B FY2030 命題子列只占合併營收 "&TEXT(PL!J{PR["B"]["pai"]},"0.00%")&"，結論不靠機器人（模型輸出，非獨立證據）。"')
    RD["A9"] = (f'="估值邊界：上檔空間 "&TEXT(Val!B{r_up},"+0.0%;-0.0%")&"，距最近評等級距邊界 "&TEXT(Val!B{r_dist},"0.0")&" 個百分點；上檔三段歸因：DCF "&TEXT(Val!B{r_a1},"+0.0%;-0.0%")&"、未調整 Comparable "&TEXT(Val!B{r_a2},"+0.0%;-0.0%")&"、相對倍數調整 "&TEXT(Val!B{r_a3},"+0.0%;-0.0%")&"；DCF 終值占企業價值（情境 B）"&TEXT(Val!B{r_tvb},"0%")&"，金融資產與權益法投資計入後占 DCF 股權價值 "&TEXT(Val!B{r_inv},"0%")')
    wb.save(path)
    return VR, PR, DR


# ---------------- 重算與讀值 ----------------
def lo_profile():
    d = os.path.join(os.environ.get("HOME", tempfile.gettempdir()), "lo_teco")
    os.makedirs(d, exist_ok=True)
    return "file://" + d

def recalc_many(srcs, outdir):
    os.makedirs(outdir, exist_ok=True)
    for i in range(0, len(srcs), 16):
        chunk = srcs[i:i + 16]
        for attempt in range(2):
            try:
                subprocess.run(["soffice", f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "xlsx", "--outdir", outdir] + chunk,
                               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
                break
            except subprocess.TimeoutExpired:
                subprocess.run(["pkill", "-f", "lo_teco"]); continue
    return [os.path.join(outdir, os.path.basename(s)) for s in srcs]

def read_vals(path, VR, DR=None):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]
    d = dict(tp=V[f"B{VR['tp']}"].value, dcf=V[f"B{VR['dcf']}"].value, cmp=V[f"B{VR['cmp']}"].value, up=V[f"B{VR['up']}"].value, rt=V[f"B{VR['rt']}"].value)
    if DR:
        I = wb["In"]; w = {}; wd = None
        for row in I.iter_rows(values_only=True):
            if row[0] in ("w_A", "w_B", "w_C"): w[row[0][-1]] = row[4]
            if row[0] == "w_dcf": wd = row[4]
        alt = sum(w[s] * wb["DCF"][f"B{DR[s]['alt']}"].value for s in SC)
        d["alt_dcf"] = alt; d["alt_tp"] = wd * alt + (1 - wd) * d["cmp"]
    return d

def run_cases(ovs):
    """ovs：[(tag, ov)] → {tag: vals}；LibreOffice 批次重算。"""
    d = tempfile.mkdtemp(prefix="teco_", dir=os.environ.get("HOME")); paths = []; VR = DR = None
    for tag, ov in ovs:
        p = os.path.join(d, f"c_{tag}.xlsx"); VR, _, DR = build(p, ov); paths.append(p)
    outs = recalc_many(paths, os.path.join(d, "o"))
    res = {tag: read_vals(o, VR, DR if tag == "base" else None) for (tag, _), o in zip(ovs, outs)}
    shutil.rmtree(d, ignore_errors=True); return res

def in_val(k, col):
    for row in ROWS:
        if row[0] == k:
            return row[{"lo": 3, "base": 4, "hi": 5}[col]]
    raise KeyError(k)

def fingerprint():
    return hashlib.sha1(json.dumps([ROWS, HR, QD], ensure_ascii=False, default=str).encode()).hexdigest()[:10]

def rating(u):
    return "強力買進" if u > 0.5 else "買進" if u > 0.25 else "中立" if u >= -0.25 else "放空" if u >= -0.5 else "強力放空"


def solve_batch(key, lo, hi, targets, px0):
    """格點批次重算（11 點）→ 對每個目標上檔找相鄰兩點線性內插；再以 5 點細格點精修一次。"""
    import numpy as np
    xs = list(np.linspace(lo, hi, 11))
    res = run_cases([(f"g{i}", {key: float(x)}) for i, x in enumerate(xs)])
    ys = [res[f"g{i}"]["up"] for i in range(len(xs))]
    out = {}
    for tgt in targets:
        if tgt is None: continue
        br = next((i for i in range(len(xs) - 1) if (ys[i] - tgt) * (ys[i + 1] - tgt) <= 0), None)
        if br is None: out[tgt] = None; continue
        a, b_ = xs[br], xs[br + 1]
        xs2 = list(np.linspace(a, b_, 5)); r2 = run_cases([(f"f{i}", {key: float(x)}) for i, x in enumerate(xs2)]); y2 = [r2[f"f{i}"]["up"] for i in range(5)]
        j = next(i for i in range(4) if (y2[i] - tgt) * (y2[i + 1] - tgt) <= 0)
        x0, x1, y0, y1 = xs2[j], xs2[j + 1], y2[j], y2[j + 1]
        out[tgt] = x0 if y1 == y0 else x0 + (tgt - y0) * (x1 - x0) / (y1 - y0)
    return out


def scan_names(path):
    """補充工作單第 3 點：具名儲存格不得長得像儲存格位址，也不得以 R／C 接數字開頭。"""
    wb = openpyxl.load_workbook(path)
    names = list(wb.defined_names)
    bad = [n for n in names if re.match(r"^[A-Za-z]{1,3}[0-9]+$", n) or re.match(r"^[RrCc][0-9]", n)]
    return names, bad


def gate_check(path, VR, PR):
    """補充工作單 7：收支關卡三個情境的公式結尾不是工作表名接數字，且數值等於 PL 頁 FY2026–FY2030 五格相加。"""
    wf = openpyxl.load_workbook(path); wv = openpyxl.load_workbook(path, data_only=True)
    out = []
    for j, s in enumerate(SC):
        c = "BCD"[j] + str(VR["gate"]); f = wf["Val"][c].value; v = wv["Val"][c].value
        five = sum(wv["PL"][f"{x}{PR[s]['fcfad']}"].value for x in "FGHIJ")
        ok_f = bool(re.fullmatch(r"=SUM\(\$?PL\.?!?\$?F\$?\d+:\$?J\$?\d+\)", f.replace("'", "")))
        out.append((s, f, v, five, ok_f and abs(v - five) < 1e-6))
    return out


def main():
    px0 = in_val("px", "base")
    jobs = [("base", {})]; meta = []
    for row in ROWS:
        if row[0] == "sec": continue
        k = row[0]
        if "只作對照，不進模型" in (row[8] or "") or "只作對照，不進模型" in (row[9] or ""): continue
        drv = SENS_LAB.get(k, row[1])
        for side in ("lo", "hi"):
            v = in_val(k, side)
            if k == "beta" and v is not None: v = BETA_B + (-0.3 if side == "lo" else 0.3)
            if v is None: continue
            b_ = in_val(k, "base")
            if not isinstance(b_, (int, float)): b_ = FXD.get(k)
            if b_ is not None and abs(v - b_) < 1e-12: continue
            tag = f"{k}_{side}"; jobs.append((tag, {k: v})); meta.append((tag, drv + ("（低）" if side == "lo" else "（高）"), f"{k}＝{v:.4g}", k))
    for s in SC:
        tag = f"only_{s}"; jobs.append((tag, {f"w_{x}": (1.0 if x == s else 0.0) for x in SC})); meta.append((tag, f"只看情境 {s}", f"w_{s}＝1，其餘 0", f"w_{s}"))
    res = run_cases(jobs)
    base = res["base"]; print("基準", base)
    cases = [dict(drv=d, set=st, key=k, **res[t]) for t, d, st, k in meta]
    up_ = base["alt_tp"] * (1 + base["up"]) / base["tp"] - 1   # 分母用換價後的現價（px0 是錨點價；2026-12-31 改）
    cases.append(dict(drv="終值替代法（DCF 終值＝FCFF(FY2032)×(1＋g)÷(WACC − g)）", set="DCF 頁替代法列", key="tv_alt", tp=base["alt_tp"], dcf=base["alt_dcf"], cmp=base["cmp"], up=up_, rt=rating(up_)))
    for c in cases: print(c["key"], c["drv"], round(c["tp"], 1), c["rt"])
    up0 = base["up"]; tiers = [0.5, 0.25, -0.25, -0.5]
    upper = min([t for t in tiers if t > up0], default=None); lower = max([t for t in tiers if t <= up0], default=None)
    revs = []
    for key, b0, lo_, hi_, note in SOLVES:
        sol = solve_batch(key, lo_, hi_, [0.0, upper, lower], px0)
        for lab, tgt in (("目標價＝現價（上檔 0%）", 0.0), (f"升一級邊界（上檔 {upper:+.0%}）" if upper is not None else None, upper), (f"降一級邊界（上檔 {lower:+.0%}）" if lower is not None else None, lower)):
            if lab is None: continue
            x = sol.get(tgt)
            revs.append(dict(label=lab, key=key, val=x if x is not None else f"區間 {lo_:+.3g}～{hi_:+.3g} 內無解", base=b0, note=note))
            print("反解", key, lab, x)
    sens = dict(base=base, cases=cases, fp=fingerprint())
    json.dump(sens, open(os.path.join(HERE, "sens.json"), "w"), ensure_ascii=False, indent=1)
    dist = os.path.join(HERE, "dist"); os.makedirs(dist, exist_ok=True)
    tmp = tempfile.mkdtemp(prefix="tecof_", dir=os.environ.get("HOME")); raw = os.path.join(tmp, NAME)
    bid = f"{VER}-{fingerprint()}"
    VR, PR, DR = build(raw, {}, sens, revs, bid)
    out = recalc_many([raw], os.path.join(tmp, "o"))[0]
    shutil.copy(out, os.path.join(dist, NAME)); shutil.rmtree(tmp, ignore_errors=True)
    OUT = os.path.join(dist, NAME)
    wbv = openpyxl.load_workbook(OUT, data_only=True)
    errs = [(ws.title, c.coordinate, c.value) for ws in wbv for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and (c.value.startswith("#") or c.value.startswith("Err:"))]
    print("錯誤值格數", len(errs), errs[:10]); assert not errs, errs
    print("Sens 狀態", wbv["Sens"]["D4"].value, "tp", wbv["Val"][f"B{VR['tp']}"].value)
    names, bad = scan_names(OUT)
    print(f"具名儲存格掃描：{len(names)} 個名稱，不合規 {len(bad)} 個", bad); assert not bad, bad
    gc = gate_check(OUT, VR, PR)
    for s, f, v, five, ok in gc: print(f"收支關卡 情境 {s}：公式 {f}；值 {v:,.1f}；PL 五格相加 {five:,.1f}；{'相符' if ok else '不符'}")
    assert all(x[-1] for x in gc), gc
    write_readme(OUT, VR, PR, DR, bid, sens, revs, len(names), gc)
    json.dump(SEGJSON, open(os.path.join(HERE, "segments.json"), "w"), ensure_ascii=False, indent=1)
    return OUT


exec(open(os.path.join(HERE, "readme_teco.py"), encoding="utf-8").read())   # write_readme（README.md 由成品讀值產生）


if __name__ == "__main__":
    OUT = main()
    for cmd in (["tools/in_layout/check_in_layout.py", OUT], ["tools/sens_coverage/check_sens_coverage.py", OUT, "--require-keycol"],
                ["tools/model_governance/check_governance.py", OUT], ["tools/model_governance/check_rating_gate.py", OUT, "--strict"],
                ["tools/model_governance/check_zero_rows.py", OUT], ["tools/model_governance/check_cached_values.py", OUT],
                ["tools/segment_check/check_segments.py", HERE]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("核對", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
    # HTML 展示層（台股不公開目標價）：重建 html.json 與 HTML，再跑兩支 HTML 核對
    HTML = OUT[:-5] + ".html"
    for cmd in (["physical_ai/teco/gen_html_json.py", OUT], ["tools/company_html/build_company_html.py", HERE],
                ["tools/company_html/check_company_html.py", HERE], ["tools/company_html/check_layout_v13.py", HTML, "--xlsx", OUT]):
        r = subprocess.run([sys.executable, os.path.join(ROOT, cmd[0])] + cmd[1:], capture_output=True, text=True, cwd=ROOT)
        print("HTML", cmd[0], "結束碼", r.returncode); print((r.stdout + r.stderr).strip()[-600:])
