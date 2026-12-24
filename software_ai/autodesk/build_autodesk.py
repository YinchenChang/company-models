#!/usr/bin/env python3
"""Autodesk（ADSK）個股模型 v0.2 建置腳本（AI 軟體應用 Project；「設計、文件與協作生產力」次產業；程式骨架沿用 veeva/，Thesis 產品家族結構參考 adobe/ v0.3）。

用法（由 make_v01.sh 呼叫；敏感度與反解由 sens_autodesk.py 呼叫本檔）：
  python3 build_autodesk.py <輸出 raw.xlsx> [--sens data/sens_v02.json] [--kreq data/kreq_v02.json] [--set 鍵=值 ...]
公開 repo：只含公司與市場事實，不含非公開情境。本版未做先驗。
"""
import datetime as dt
import hashlib
import json
import os
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L_
from openpyxl.workbook.defined_name import DefinedName

import autodesk_inputs as HI
from autodesk_inputs import D, HCOLS, HIST, HLAB, HSUF, INP, SCN_ROWS, SEC

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "data")
VERSION = "v0.2"
FILE_DATE = os.environ.get("VDATE", "20261207")
BUILD_DATE = f"{FILE_DATE[:4]}-{FILE_DATE[4:6]}-{FILE_DATE[6:]}"
YEARS = list(range(2024, 2034))
YC = {y: L_(3 + i) for i, y in enumerate(YEARS)}          # C..L；FY2027E＝F
FC = list(range(2028, 2034))
SC = ["A", "B", "C"]
SCN_NAME = {"A": "情境 A（AI 製圖席位侵蝕慢、AI 計價放量）", "B": "情境 B（基準）", "C": "情境 C（AI 製圖席位侵蝕快、AI 計價慢）"}
BLUE, BOLD = Font(color="0000FF"), Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")

# ───────── 列號對照（模組層級；gen_html_json.py 匯入）─────────
P_OFF = {"title": 0, "yr": 1, "sub": 2, "ps": 3, "rev": 4, "g": 5, "chk": 6, "core": 7, "airev": 8, "chk2": 9, "cogs": 10, "gp": 11, "gm": 12, "opx": 13,
         "ebit": 14, "ebitm": 15, "oth": 16, "pt": 17, "tax": 18, "ni": 19, "nim": 20, "eps": 21, "nig": 22, "sh": 23, "she": 24, "ngcogs": 25, "ngopx": 26,
         "ngop": 27, "ngopm": 28, "sbc": 29, "adj": 30, "restr": 31, "ngeps": 32, "inf": 33, "segaec": 34, "segacad": 35, "segmfg": 36, "chk3": 37, "nt": 38}
C_OFF = {"title": 0, "yr": 1, "rev": 2, "gr": 3, "ebit": 4, "tax": 5, "nopat": 6, "da": 7, "cx": 8, "wc": 9, "sbcab": 10, "fcff": 11, "int": 12, "fcf": 13, "bb": 14,
         "cash": 15, "t": 16, "cf": 17, "df": 18, "pv": 19, "spv": 20, "n33": 21, "tv": 22, "tvdf": 23, "tvpv": 24, "ev": 25, "nc": 26, "eq": 27, "shv": 28, "ps0": 29,
         "ps1": 30, "tvsh": 31, "gate": 32, "mincash": 33, "sbcpv": 34}
T_OFF = {k: i for i, k in enumerate(["title", "yr", "n", "gA", "eA", "acad0", "acad", "lacad", "gE", "eP", "aec0", "aec", "laec", "gM", "mfg0", "mfg", "lmfg", "loss",
                                     "ntf", "nt", "base", "ad", "aiRev", "tasks", "price", "sub", "gO", "ps", "rev", "gr", "cpt", "pcost", "emb", "inc", "net", "npc",
                                     "brk", "share", "chk"])}
PSP = max(P_OFF.values()) + 2
TSP = max(T_OFF.values()) + 2
PB = {s: {k: 5 + i * PSP + v for k, v in P_OFF.items()} for i, s in enumerate(SC)}
CB = {s: {k: 5 + i * 37 + v for k, v in C_OFF.items()} for i, s in enumerate(SC)}
TB = {s: {k: 14 + i * TSP + v for k, v in T_OFF.items()} for i, s in enumerate(SC)}
# 標準損益表（情境 B；HTML 用）放在 PL 頁最後
SIS0 = 5 + 3 * PSP + 1
SIS = {k: SIS0 + i for i, k in enumerate(["title", "yr", "rev", "g", "cogs", "gp", "gm", "opx", "ebit", "ebitm", "oth", "pt", "tax", "ni", "nim", "eps", "nig", "ngeps", "ngop", "ngopm"])}

# Q4E 頁列號
Q4 = {k: 5 + i for i, k in enumerate(["sub", "ps", "rev", "ngcogs", "ngopx", "ngop", "sbc", "adj", "restr", "cogs", "ebit", "oth", "pt", "tax", "ni", "da", "cx", "nwc",
                                      "nopat", "fcff", "fcf", "bb", "cash", "ngeps", "eps"])}


def f_(ws, cell, v, fmt=None, bold=False, blue=False, fill=None, wrap=False):
    c = ws[cell]
    c.value = v
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = BOLD
    if blue:
        c.font = BLUE
    if fill:
        c.fill = fill
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def addname(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def tf(*parts):
    out = []
    for p in parts:
        if isinstance(p, str):
            for i in range(0, len(p), 200):
                out.append('"' + p[i:i + 200].replace('"', '""') + '"')
        elif p[1] is None:
            out.append(p[0])
        else:
            out.append(f'({p[0]})' if p[1] == "@" else f'TEXT({p[0]},"{p[1]}")')   # 文字式不經 TEXT：LibreOffice 會把「4.3%」之類的字串轉回數字
    return "=" + "&".join(out)


def tier_f(cell):
    return f'IF({cell}>0.5,"強力買進",IF({cell}>0.25,"買進",IF({cell}>=-0.25,"中立",IF({cell}>=-0.5,"放空","強力放空"))))'


def parse_ov(argv):
    ov = {}
    for i, a in enumerate(argv):
        if a == "--set":
            k, v = argv[i + 1].split("=", 1)
            try:
                ov[k] = float(v)
            except ValueError:
                ov[k] = dt.datetime.fromisoformat(v)      # 日期（還原舊輸入的核對用）
    return ov


EXTRA_CASES = [   # (標籤, 設定文字, 方向, [(鍵, 值)...], 鍵欄文字)
    ("token 價格與 AI 加價售價聯動（價格 2 倍）", "tk_pscale＝2；link_pass＝1（成本與售價同步）", "高", [("tk_pscale", 2.0), ("link_pass", 1.0)], "tk_pscale+link_pass"),
    ("token 價格與 AI 加價售價聯動（價格 0.5 倍）", "tk_pscale＝0.5；link_pass＝1（成本與售價同步）", "低", [("tk_pscale", 0.5), ("link_pass", 1.0)], "tk_pscale+link_pass"),
    ("同業 P/S＝資料庫最近一季中位（工作單 G7 對照案）", f"ps_peer＝{HI.PP['db_last_quarter']['median']:.2f}（僅 {HI.PP['db_last_quarter']['n_peers']} 家同業有該季資料；基準 {HI.PP['peer_median_ps']:.2f}）", "高", [("ps_peer", HI.PP["db_last_quarter"]["median"])], "ps_peer+db"),
    ("相對倍數取 P/S 單讀數：relmult_hist 的 ps_only（工作單 G5.1）", f"rel_mult＝ps_only {HI.RM['sens']['ps_only']:.3f}（基準＝幾何平均 {HI.RM_FWD:.3f}）", "低" if HI.RM['sens']['ps_only'] < HI.RM_FWD else "高", [("rel_mult", HI.RM["sens"]["ps_only"])], "rel_mult+ps_only"),
    ("相對倍數取前瞻 PSG 單讀數（同口徑賣方共識成長比）", f"rel_mult＝{HI.PSG_FWD:.3f}（基準 {HI.RM_FWD:.3f}）", "高" if HI.PSG_FWD > HI.RM_FWD else "低", [("rel_mult", "=rm_psg")], "rel_mult+psg_fwd"),
    ("同業去掉 Figma（中位數目前就是 Figma；其餘四家中位）", f"ps_peer＝{HI.PS_XFIG:.3f}（基準 {HI.PP['peer_median_ps']:.3f}）", "低" if HI.PS_XFIG < HI.PP["peer_median_ps"] else "高", [("ps_peer", HI.PS_XFIG)], "ps_peer+xfig"),
    ("相對倍數取工具原方法 geo_base（TTM 成長比；含 NTM 墊高）", f"rel_mult＝{HI.RM['geo_base']:.3f}（基準 {HI.RM_FWD:.3f}）", "高" if HI.RM['geo_base'] > HI.RM_FWD else "低", [("rel_mult", HI.RM["geo_base"])], "rel_mult+ttm"),
    ("相對倍數＝現行相對值（溢價維持現價水準；診斷案）", f"rel_mult＝{HI.PP_OWN / HI.PP['peer_median_ps']:.3f}（基準 {HI.RM_FWD:.3f}）", "低" if HI.PP_OWN / HI.PP['peer_median_ps'] < HI.RM_FWD else "高", [("rel_mult", HI.PP_OWN / HI.PP["peer_median_ps"])], "rel_mult+now"),
    ("AI 製圖席位侵蝕加倍（三情境同動）", "repl_A／B／C＝2%／6%／12%（基準 1%／3%／6%）", "高", [("repl_A", 0.02), ("repl_B", 0.06), ("repl_C", 0.12)], "repl_ABC+x2"),
    ("AutoCAD 席位不因 AI 減少（三情境同動）", "repl_A／B／C＝0", "低", [("repl_A", 0.0), ("repl_B", 0.0), ("repl_C", 0.0)], "repl_ABC+zero"),
    ("AI 計價採用率減半（三情境同動）", "ad_A／B／C＝20%／10%／4%（基準 40%／20%／8%）", "低", [("ad_A", 0.20), ("ad_B", 0.10), ("ad_C", 0.04)], "ad_ABC+half"),
    ("AI 計價採用率為 0（三情境同動；Autodesk 收不到工程資料與代理的錢）", "ad_A／B／C＝0；ai_rev_27＝0", "低", [("ad_A", 0.0), ("ad_B", 0.0), ("ad_C", 0.0), ("ai_rev_27", 0.0)], "ad_ABC+zero"),
    ("平台侵蝕與 AutoCAD 同幅（AEC、MFG 席位也被 AI 取代；plat_fac＝1）", "plat_fac＝1（基準 0.25）", "高", [("plat_fac", 1.0)], "plat_fac+one"),
    ("情境權重偏 C（A／B／C＝10%／40%／50%）", "tp_wA＝0.10、tp_wB＝0.40、tp_wC＝0.50", "低", [("tp_wA", 0.10), ("tp_wB", 0.40), ("tp_wC", 0.50)], "tp_w+C"),
]
SIDE_NOTE = {"rel_mult": "（歷史低／高）", "tk_pscale": "（上界：只動成本一邊，售價不連動；聯動案另列）", "route": "（路由到便宜模型：全部走 Luna）", "link_pass": "（價格傳導到售價）", "ntm_28": "（NTM 逆風為 0）"}


def case_jobs():
    """敏感度案例清單：[(key, side, label, setting, [(k, v)])]，供 敏感度程式 使用"""
    out = []
    for it in INP:
        if it[0] == SEC:
            continue
        key, lab, unit, lo, base, hi = it[:6]
        for side, val in (("低", lo), ("高", hi)):
            if val is None:
                continue
            if not isinstance(base, (str, D)) and not isinstance(val, str) and abs(val - base) < 1e-12:
                continue
            if isinstance(base, D):
                continue
            fm = (lambda x: "公式（" + x.lstrip("=") + "）" if isinstance(x, str) else (f"{x:.1%}" if unit == "%" else f"{x:g}"))
            bs = "公式" if isinstance(base, str) else fm(base)
            out.append((key, side, f"{lab.split('（')[0]}：{side}{SIDE_NOTE.get(key, '') if side == '高' or key in ('route', 'rel_mult') else ''}",
                        f"低／基準／高＝{fm(lo) if lo is not None else '—'}／{bs}／{fm(hi) if hi is not None else '—'}", [(key, val)]))
    for lab, st, side, sets, kc in EXTRA_CASES:
        out.append((kc, side, lab, st, sets))
    return out


def build(out, ov=None, sens=None, kreq=None):
    ov = ov or {}
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    names = ["README", "In", "Hist", "Q4E", "Thesis", "PL", "CF", "Val", "RevDCF", "Recon", "Sens", "Sources"]
    W = {n: wb.create_sheet(n) for n in names}
    keyrow = {}
    # ───────── In ─────────
    In = W["In"]
    f_(In, "A1", "In — 輸入（藍字；基準欄 E 進主模型；D／F＝敏感度低／高，只用於 Sens 頁、不進目標價；情境 A／B／C 的驅動見本頁最後一節「情境驅動對照」）。金額 US$M；每股 US$；股數百萬股。標記：Verified／Interested-party／Analogy／Assumed／Derived；Interested-party 列須有來源誘因。")
    f_(In, "A2", "事實總帳：data/facts_autodesk.csv（逐列出處）與 data/research_autodesk.md；Tokenomics v22.5 快照 data/tokenomics_snapshot_v22.5.json。本版未做先驗。")
    for j, h in enumerate(["鍵", "項目", "單位", "敏感度低", "基準", "敏感度高", "標記", "來源", "說明", "來源誘因（Interested-party 列）"], 1):
        f_(In, f"{L_(j)}3", h, bold=True, fill=HDR)
    r = 4
    for it in INP:
        if it[0] == SEC:
            f_(In, f"A{r}", it[1], bold=True)
            r += 1
            continue
        key, lab, unit, lo, base, hi, tag, src, note, inc = it
        if key in ov:
            base = ov[key]
        keyrow[key] = r
        f_(In, f"A{r}", key)
        f_(In, f"B{r}", lab)
        f_(In, f"C{r}", unit)
        if lo is not None:
            f_(In, f"D{r}", lo, blue=True)
        f_(In, f"E{r}", base, blue=not (isinstance(base, str) and base.startswith("=")))
        if hi is not None:
            f_(In, f"F{r}", hi, blue=True)
        f_(In, f"G{r}", tag)
        f_(In, f"H{r}", src)
        if note:
            f_(In, f"I{r}", note)
        if inc:
            f_(In, f"J{r}", inc)
        if isinstance(base, D):
            In[f"E{r}"].number_format = "yyyy-mm-dd"
        elif unit == "%":
            for c in "DEF":
                In[f"{c}{r}"].number_format = "0.0%"
        addname(wb, key, f"In!$E${r}")
        r += 1
    # 派生比率鍵（不進 In 區間表，放在 Thesis 頂端）：cogs_adj_sh 在 Hist 後定義
    r += 1
    f_(In, f"A{r}", "J. 情境驅動對照（三情境並排，進加權目標價；本節只引用上方各列，修改請改上方藍字）", bold=True)
    r += 1
    for j, h in enumerate(["鍵", "項目", "單位", "情境 A（取代慢、放量）", "情境 B（基準）", "情境 C（取代快、慢）", "標記", "說明"], 1):
        f_(In, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    SCN_HDR = r
    r += 1
    SCNROW = {}
    for k, lab, unit, ks in SCN_ROWS:
        f_(In, f"A{r}", k)
        f_(In, f"B{r}", lab)
        f_(In, f"C{r}", unit)
        for c, kk in zip("DEF", ks):
            f_(In, f"{c}{r}", f"=E{keyrow[kk]}", "0.0%" if unit == "%" else None)
        f_(In, f"G{r}", "Derived")
        f_(In, f"H{r}", "引用 In 頁 " + "／".join(ks) + "；說明見上方各列")
        SCNROW[k] = r
        r += 1
    In.column_dimensions["B"].width = 62
    In.column_dimensions["H"].width = 60
    In.column_dimensions["I"].width = 50
    # ───────── Hist ─────────
    H = W["Hist"]
    f_(H, "A1", "Hist — 歷史財務（US$M；股數百萬股、每股 US$；會計年度截止 1 月 31 日；來源：10-K FY2026、Q4 FY2026 與 Q1–Q3 FY2027 新聞稿、10-Q Q3 FY2027 與 SEC XBRL companyfacts，逐列出處見 data/facts_autodesk.csv；Q4 FY2026 為全年減 9M 推得）。產品家族為 Q3 FY2027 起的新口徑（舊口徑年度以 9M 重分類比例換算，Derived，見 O 欄）。公式只引用本頁。", bold=True)
    for j, h in enumerate(["項目", "鍵"] + HLAB + ["標記", "來源", "說明／來源誘因"], 1):
        f_(H, f"{L_(j)}2", h, bold=True, fill=HDR)
    hr = {k: 3 + i for i, (k, *_r) in enumerate(HIST)}
    for key, lab, vals, tag in HIST:
        rr = hr[key]
        f_(H, f"A{rr}", lab)
        f_(H, f"B{rr}", key)
        for c, sf, v in zip(HCOLS, HSUF, vals):
            if v == "sum":
                f_(H, f"{c}{rr}", f"=H{rr}+G{rr}", "#,##0.000")
            elif isinstance(v, str):
                f_(H, f"{c}{rr}", v.format(r=rr, **hr), "#,##0.000")
            elif v is None:
                f_(H, f"{c}{rr}", "未找到")
            else:
                f_(H, f"{c}{rr}", v, "#,##0.000" if abs(v) < 1e5 else "#,##0", blue=True)
            if v is not None or c == "I":
                addname(wb, f"h_{key}_{sf}", f"Hist!${c}${rr}")
        f_(H, f"M{rr}", tag)
        f_(H, f"N{rr}", "10-K FY2026／各季新聞稿與 10-Q／SEC XBRL（facts_autodesk.csv）")
        if tag == "Interested-party":
            f_(H, f"O{rr}", "來源誘因：公司自訂 non-GAAP 或 KPI（非 GAAP 營業利益、開票）口徑，傾向呈現成長與獲利改善；定義可變更；FY2027 各季非 GAAP 營業利益＝GAAP 營業利益＋SBC＋無形資產攤銷＋重組＋併購費用（EPS 調節每股金額 × 稀釋股數，Derived）")
        elif key == "nwc":
            f_(H, f"O{rr}", "＝營業現金流 − 淨利 − 折舊攤銷 − SBC（現金流量表恆等式；含遞延所得稅、合約取得成本攤銷與資本化、遞延營收變動）；FY2025 為多年期合約改年度開票的轉換年")
        elif key in ("aec", "acad", "mfg", "ps"):
            f_(H, f"O{rr}", "新口徑（Q3 FY2027 新聞稿；9M FY2026、9M FY2027、Q3 為公司數字）；FY2024、FY2025、Q4 FY2026 以舊口徑加上舊「其他」依 9M FY2026 重分類比例（AEC 2、AutoCAD 42、MFG 8、其他產品 40，共 92）分攤（Derived）；Q1、Q2 FY2027 以 9M 減 Q3 再依舊口徑分拆（Derived）")
        elif key == "am":
            f_(H, f"O{rr}", "9M FY2026 為損益表開發技術 73＋購入無形資產 40＝113；FY2026 非 GAAP 調節 139（Q4 34）與 9M 加總 147 不一致，差異 8 分不出來（見 Recon 第 9 節）")
        elif key == "rev_ltm1":
            f_(H, f"O{rr}", "＝9M FY2026 營收 5,249＋Q4 FY2025 營收 1,639（FY2025 6,131 − 9M FY2025 4,492）")
        elif key == "capsw":
            f_(H, f"O{rr}", "Autodesk 現金流量表無資本化軟體單列；本列為 0（Derived）")
    # 欄 L 在 Hist 為 Q3'26，標記欄實際從 M 起：修正表頭
    for j, h in enumerate(["項目", "鍵"] + HLAB + ["標記", "來源", "說明／來源誘因"], 1):
        f_(H, f"{L_(j)}2", h, bold=True, fill=HDR)
    rr = 3 + len(HIST) + 1
    f_(H, f"A{rr}", "核對：三大家族＋其他產品 − 營收合計（應為 0；Q1、Q2 FY2027 換算值允許 ±0.1）", bold=True)
    for c in HCOLS:
        if c in ("F", "G", "H", "I", "J", "K", "L", "C", "D", "E"):
            f_(H, f"{c}{rr}", f"=IFERROR({c}{hr['sub']}+{c}{hr['ps']}-{c}{hr['rev']},\"n/a\")", "0.000")
    addname(wb, "cogs_adj_sh", f"Hist!$C${rr + 2}")
    f_(H, f"A{rr + 2}", "GAAP 營業成本與非 GAAP 營業成本之差 ÷ 非 GAAP 調節合計（近四季；成本內含的 SBC 與購入無形資產攤銷占調節比）")
    f_(H, f"C{rr + 2}", "=(h_cogs_9m27-h_ngcogs_9m27)/(h_ngoi_9m27-h_oi_9m27)", "0.0%")
    H.column_dimensions["A"].width = 52
    # ───────── Q4E ─────────
    Q = W["Q4E"]
    f_(Q, "A1", "Q4E — Q4 FY2027 預測（US$M；單季；三情境相同）。Q4 為尚未公布的一季：三大產品家族年增與其他產品年增為 Assumed（區間見 In 頁）；非 GAAP 營業利益率 q4_ngm 為 Assumed（參考 Q4 FY2026 的 38.3%）；無形資產攤銷以 Q3 實績延續；重組與併購費用、稅務準備迴轉依公司指引附註。公司指引只在 Recon 對照。", bold=True)
    f_(Q, "A2", "FY2027E＝9M26 實績（Hist）＋本頁；Q4 自由現金流為 DCF 的第一期（折現期中點＝距評價日 0.5 個單季）。")
    for j, h in enumerate(["項目", "Q4 2026E", "說明"], 1):
        f_(Q, f"{L_(j)}4", h, bold=True, fill=HDR)
    q = Q4

    def qrow(k, lab, fm, nf="#,##0.0", note=""):
        f_(Q, f"A{q[k]}", lab)
        f_(Q, f"B{q[k]}", fm, nf)
        if note:
            f_(Q, f"C{q[k]}", note)
    qrow("sub", "三大產品家族營收（AEC＋AutoCAD＋MFG）", "=h_sub_q426*(1+q4_yoy)", note="Q4 FY2026 三大家族 1,852.7 × (1＋年增)；Q4 FY2027 無 NTM 效果（法說會）")
    qrow("ps", "其他產品營收（M&E＋營運維護）", "=h_ps_q426*(1+q4_ps_yoy)", note="Q4 FY2026 其他產品 104.3 × (1＋年增)；含 MaintainX 整季")
    qrow("rev", "營收合計", f"=B{q['sub']}+B{q['ps']}")
    qrow("ngcogs", "非 GAAP 營業成本", f"=ng_cogs*B{q['rev']}")
    qrow("ngopx", "非 GAAP 營業費用", f"=B{q['rev']}-B{q['ngcogs']}-B{q['ngop']}")
    qrow("ngop", "非 GAAP 營業利益", f"=q4_ngm*B{q['rev']}")
    qrow("sbc", "股票薪酬", f"=sbc_pct*B{q['rev']}")
    qrow("adj", "非 GAAP 調節其他項（開發技術與購入無形資產攤銷）", "=am_q4", note="延用 Q3 FY2027 實績 61（含 MaintainX；Assumed）")
    qrow("restr", "重組與併購費用（非 GAAP 其餘調節項）", "=restr_q4")
    qrow("cogs", "營業成本（GAAP）", f"=B{q['ngcogs']}+cogs_adj_sh*(B{q['sbc']}+B{q['adj']}+B{q['restr']})")
    qrow("ebit", "營業利益（GAAP）", f"=B{q['ngop']}-B{q['sbc']}-B{q['adj']}-B{q['restr']}")
    qrow("oth", "利息與其他收入淨額（利息收入 − 利息費用）", "=int_y*(cash_0-acq_cash)/4-kd_pre*debt_0/4", note="債務本金 4,500 × 票面約 3.97%；現金與有價證券 × 收益率；策略性投資損益不預測")
    qrow("pt", "稅前利益", f"=B{q['ebit']}+B{q['oth']}")
    qrow("tax", "所得稅（含 Q4 稅務準備迴轉）", f"=MAX(0,B{q['pt']})*tax+tx_q4adj", note="稅務準備迴轉只影響 GAAP 淨利，NOPAT 照稅率計")
    qrow("ni", "稅後淨利（GAAP）", f"=B{q['pt']}-B{q['tax']}")
    qrow("da", "折舊與攤銷（含購入無形資產攤銷）", f"=dep_pct*B{q['rev']}+am_q4")
    qrow("cx", "資本支出（含資本化軟體）", f"=cx_pct*B{q['rev']}")
    qrow("nwc", "營運資金流入（第四季開票旺季）", f"=nwc_q4r*B{q['rev']}", note="校到公司 FY2027 自由現金流指引中點隱含的 Q4 自由現金流約 796（In 頁 nwc_q4r）")
    qrow("nopat", "NOPAT", f"=IF(B{q['ebit']}>0,B{q['ebit']}*(1-tax),B{q['ebit']})")
    qrow("fcff", "FCFF（SBC 費用化；sbc_ab＝1 時加回）", f"=B{q['nopat']}+B{q['da']}-B{q['cx']}+B{q['nwc']}+sbc_ab*B{q['sbc']}", note="第一期 DCF 現金流（折現期中點）")
    qrow("fcf", "自由現金流（現金口徑近似）", f"=B{q['fcff']}+(1-sbc_ab)*B{q['sbc']}+B{q['oth']}*(1-IF(B{q['pt']}>0,tax,0))")
    qrow("bb", "回購", "=bb_q4")
    qrow("cash", "期末現金與有價證券", f"=cash_0-acq_cash+B{q['fcf']}-B{q['bb']}")
    qrow("ngeps", "非 GAAP EPS（US$）", f"=(B{q['ngop']}+B{q['oth']})*(1-tax)/sh_eps0", note="非 GAAP 稅率以 tax 近似")
    qrow("eps", "GAAP EPS（US$）", f"=B{q['ni']}/sh_eps0")
    Q.column_dimensions["A"].width = 46
    Q.column_dimensions["C"].width = 60
    # ───────── Thesis ─────────
    T = W["Thesis"]
    f_(T, "A1", "Thesis — 命題模組（設計軟體：按席位的 AutoCAD 對比雲端與工程資料平台）：AutoCAD 與 LT＝無侵蝕路徑 ×（1＋年增 − AI 製圖席位侵蝕）；AEC、MFG＝無侵蝕路徑 ×（1＋年增 − 平台席位侵蝕）；三大家族再乘 NTM 期間效果（FY2028 起）；AI 計價營收＝三大家族 × 採用率 × 加價率；其他產品（M&E＋營運維護）另列；AI 淨效果＝AI 計價營收 − 席位侵蝕損失 − 增量推論成本", bold=True)
    f_(T, "A2", "推論成本：每任務 token 取 Tokenomics 工作負載（公司未揭露 token，標 Analogy）× 市場價（組合價）÷ 成功率；任務數＝AI 計價營收 ÷ 每任務等效售價；內嵌（未計價）AI 成本另計，兩者只扣增量（基期已含在近四季成本率）。NTM 營收效果不影響非 GAAP 營業利益（管理層：對營業利益金額與自由現金流大致中性）。")
    f_(T, "A4", "有效 token 價格與每任務成本（US$；所有情境共用）", bold=True)
    pr = {"pf": 5, "pc": 6, "po": 7, "cost0": 8}
    for k, lab, fm, nf in [("pf", "有效新鮮輸入價（US$／百萬 token；組合價，route＝1 時全 Luna）", "=IF(route=1,tkp_fL,mix_L*tkp_fL+mix_T*tkp_fT+mix_S*tkp_fS)", "0.0000"),
                           ("pc", "有效快取輸入價", "=IF(route=1,tkp_cL,mix_L*tkp_cL+mix_T*tkp_cT+mix_S*tkp_cS)", "0.0000"),
                           ("po", "有效輸出價", "=IF(route=1,tkp_oL,mix_L*tkp_oL+mix_T*tkp_oT+mix_S*tkp_oS)", "0.0000"),
                           ("cost0", "每解決任務推論成本（FY2027 價格；US$）＝倍數×(新鮮×價＋快取×價＋輸出×價)÷10^6 × 價格倍數 ÷ 成功率",
                            "=ctx_m*(tok_fresh*C5+tok_cache*C6+tok_dec*C7)/1000000*tk_pscale/succ", "0.00000")]:
        f_(T, f"A{pr[k]}", lab)
        f_(T, f"C{pr[k]}", fm, nf)
    addname(wb, "tk_cost0", "Thesis!$C$8")
    f_(T, "A9", "對照：每任務等效售價（US$）／推論成本占售價比")
    f_(T, "C9", "=price_0", "0.00")
    f_(T, "D9", "=C8/price_0", "0.0%")
    f_(T, "A10", "NTM 期間效果（明列）：FY2027 營收年增約 +1.5 個百分點（已含於實績；Q1 +3.5、Q3／Q4 無效果）；FY2028 上半年轉為逆風（ntm_28，水準效果，FY2028 起延續）；營業利益金額與自由現金流大致中性（營收以總額認列、夥伴佣金改列費用）；現金面：FY2025 多年期合約改年度開票的現金流出已過（nwc_k 低案）")
    f_(T, "A11", "內嵌（未計價）AI 成本：FY2027 占營收 ＝ In 頁 emb_pct；使用量年增 emb_g；token 價格年變動 pd_tok（待 AI供應鏈 登錄）")
    for s in SC:
        R = TB[s]
        f_(T, f"A{R['title']}", f"{SCN_NAME[s]}：命題模組", bold=True)
        labels = {"yr": "年度", "n": "年數（自 FY2027 起）", "gA": "AutoCAD 與 LT 核心年增（不含 AI 侵蝕；FY2028→FY2033 線性收斂）",
                  "eA": "AutoCAD 與 LT 的 AI 製圖席位年侵蝕＝可取代席位減少率 × 可取代占比", "acad0": "AutoCAD 與 LT：無侵蝕路徑（US$M；不含 NTM 與 AI 計價）", "acad": "AutoCAD 與 LT：含侵蝕（US$M）",
                  "lacad": "AI 侵蝕：AutoCAD 與 LT 席位損失（US$M，累積）", "gE": "AEC 核心年增（不含侵蝕；線性收斂）", "eP": "AEC 與 MFG 平台席位的 AI 年侵蝕＝減少率 × 平台係數",
                  "aec0": "AEC：無侵蝕路徑（US$M）", "aec": "AEC：含侵蝕（US$M）", "laec": "AI 侵蝕：AEC 席位損失（US$M，累積）", "gM": "MFG 核心年增（不含侵蝕；線性收斂）",
                  "mfg0": "MFG：無侵蝕路徑（US$M）", "mfg": "MFG：含侵蝕（US$M）", "lmfg": "AI 侵蝕：MFG 席位損失（US$M，累積）",
                  "loss": "AI 侵蝕合計（AutoCAD＋AEC＋MFG；US$M，累積）", "ntf": "NTM 期間效果（三大家族營收水準；FY2028 起＝ntm_28）",
                  "nt": "NTM 營收效果（US$M；不影響非 GAAP 營業利益）", "base": "三大家族營收（含侵蝕與 NTM；不含 AI 計價；US$M）",
                  "ad": "AI 計價採用率（占三大家族；FY2027 為隱含值，之後線性升到 FY2033）", "aiRev": "AI 計價營收（US$M）＝三大家族 × 採用率 × 加價率",
                  "tasks": "AI 任務數（百萬次）＝AI 計價營收 ÷ 每任務等效售價", "price": "每任務等效售價（US$）",
                  "sub": "三大家族營收合計（US$M）＝含 NTM 的核心＋AI 計價", "gO": "其他產品年增（線性收斂）", "ps": "其他產品營收（M&E＋營運維護；US$M）", "rev": "營收合計（US$M）", "gr": "營收年增率",
                  "cpt": "每任務推論成本（US$，含價格年變動）", "pcost": "AI 任務的推論成本（US$M）",
                  "emb": "內嵌（未計價）AI 推論成本（US$M）", "inc": "增量推論成本（US$M）＝(任務成本 − FY2027) ＋ (內嵌 − 基期成本率已含部分)",
                  "net": "AI 淨效果（US$M）＝AI 計價營收 − AI 侵蝕合計 − 增量推論成本", "npc": "AI 淨效果占無侵蝕三大家族比",
                  "brk": "損益兩平每任務售價（US$；使 AI 淨效果＝0）",
                  "share": "推論成本（任務＋內嵌）占非 GAAP 營業成本比", "chk": "檢查：營收 − (三大家族＋AI 計價＋其他產品)"}
        for k, lab in labels.items():
            f_(T, f"A{R[k]}", lab)
        for y in range(2026, 2034):
            c, pc = YC[y], YC[y - 1]
            n = f"{c}{R['n']}"
            if y == 2026:
                f_(T, f"{c}{R['yr']}", "FY2026A", bold=True)
                f_(T, f"{c}{R['sub']}", "=h_sub_26", "#,##0.0")
                f_(T, f"{c}{R['acad']}", "=h_acad_26", "#,##0.0")
                f_(T, f"{c}{R['aec']}", "=h_aec_26", "#,##0.0")
                f_(T, f"{c}{R['mfg']}", "=h_mfg_26", "#,##0.0")
                f_(T, f"{c}{R['ps']}", "=h_ps_26", "#,##0.0")
                continue
            f_(T, f"{c}{R['yr']}", f"FY{y}E", bold=True)
            f_(T, f"{c}{R['n']}", y - 2027)
            if y == 2027:
                q4s = f"Q4E!B{Q4['sub']}"
                f_(T, f"{c}{R['sub']}", f"=h_sub_9m27+{q4s}", "#,##0.0")
                f_(T, f"{c}{R['ps']}", f"=h_ps_9m27+Q4E!B{Q4['ps']}", "#,##0.0")
                f_(T, f"{c}{R['ntf']}", 0, "0.0%")
                f_(T, f"{c}{R['nt']}", "=ntm_27*h_rev_26", "#,##0.0")
                f_(T, f"{c}{R['base']}", f"={c}{R['sub']}-ai_rev_27", "#,##0.0")
                for k, hk in (("acad", "acad"), ("aec", "aec")):
                    f_(T, f"{c}{R[k + '0']}", f"={c}{R['base']}*(h_{hk}_9m27+{q4s}*h_{hk}_q327/h_sub_q327)/{c}{R['sub']}", "#,##0.0")
                    f_(T, f"{c}{R[k]}", f"={c}{R[k + '0']}", "#,##0.0")
                f_(T, f"{c}{R['mfg0']}", f"={c}{R['base']}-{c}{R['acad0']}-{c}{R['aec0']}", "#,##0.0")
                f_(T, f"{c}{R['mfg']}", f"={c}{R['mfg0']}", "#,##0.0")
                f_(T, f"{c}{R['ad']}", f"=IFERROR(ai_rev_27/(ai_px*{c}{R['base']}),0)", "0.00%")
                f_(T, f"{c}{R['aiRev']}", "=ai_rev_27", "#,##0.0")
                f_(T, f"{c}{R['price']}", "=price_0", "0.000")
                f_(T, f"{c}{R['gr']}", f"={c}{R['rev']}/h_rev_26-1", "0.0%")
                for k in ("lacad", "laec", "lmfg"):
                    f_(T, f"{c}{R[k]}", 0, "#,##0.0")
            else:
                f_(T, f"{c}{R['gA']}", f"=g_acad_28+(g_acad_33-g_acad_28)*({n}-1)/5", "0.0%")
                f_(T, f"{c}{R['eA']}", f"=repl_{s}*acad_exp", "0.00%")
                f_(T, f"{c}{R['gE']}", f"=g_aec_28+(g_aec_33-g_aec_28)*({n}-1)/5", "0.0%")
                f_(T, f"{c}{R['eP']}", f"=repl_{s}*plat_fac", "0.00%")
                f_(T, f"{c}{R['gM']}", f"=g_mfg_28+(g_mfg_33-g_mfg_28)*({n}-1)/5", "0.0%")
                for k, g, e in (("acad", "gA", "eA"), ("aec", "gE", "eP"), ("mfg", "gM", "eP")):
                    f_(T, f"{c}{R[k + '0']}", f"={pc}{R[k + '0']}*(1+{c}{R[g]})", "#,##0.0")
                    f_(T, f"{c}{R[k]}", f"={pc}{R[k]}*(1+{c}{R[g]}-{c}{R[e]})", "#,##0.0")
                    f_(T, f"{c}{R['l' + k]}", f"={c}{R[k + '0']}-{c}{R[k]}", "#,##0.0")
                f_(T, f"{c}{R['ntf']}", "=ntm_28", "0.0%")
                f_(T, f"{c}{R['nt']}", f"=({c}{R['acad']}+{c}{R['aec']}+{c}{R['mfg']})*{c}{R['ntf']}", "#,##0.0")
                f_(T, f"{c}{R['base']}", f"={c}{R['acad']}+{c}{R['aec']}+{c}{R['mfg']}+{c}{R['nt']}", "#,##0.0")
                f_(T, f"{c}{R['ad']}", f"=$F{R['ad']}+(ad_{s}-$F{R['ad']})*{n}/6", "0.00%")
                f_(T, f"{c}{R['aiRev']}", f"={c}{R['base']}*{c}{R['ad']}*ai_px*tk_pscale^link_pass", "#,##0.0")
                f_(T, f"{c}{R['price']}", "=price_0*tk_pscale^link_pass", "0.000")
                f_(T, f"{c}{R['sub']}", f"={c}{R['base']}+{c}{R['aiRev']}", "#,##0.0")
                f_(T, f"{c}{R['gO']}", f"=g_oth_28+(g_oth_33-g_oth_28)*({n}-1)/5", "0.0%")
                f_(T, f"{c}{R['ps']}", f"={pc}{R['ps']}*(1+{c}{R['gO']})", "#,##0.0")
                f_(T, f"{c}{R['gr']}", f"={c}{R['rev']}/{pc}{R['rev']}-1", "0.0%")
            f_(T, f"{c}{R['loss']}", f"={c}{R['lacad']}+{c}{R['laec']}+{c}{R['lmfg']}", "#,##0.0")
            f_(T, f"{c}{R['tasks']}", f"={c}{R['aiRev']}/{c}{R['price']}", "#,##0.0")
            f_(T, f"{c}{R['rev']}", f"={c}{R['sub']}+{c}{R['ps']}", "#,##0.0")
            f_(T, f"{c}{R['cpt']}", f"=tk_cost0*(1+pd_tok)^{n}", "0.00000")
            f_(T, f"{c}{R['pcost']}", f"={c}{R['tasks']}*{c}{R['cpt']}", "#,##0.00")
            f_(T, f"{c}{R['emb']}", f"=emb_pct*$F{R['rev']}*((1+emb_g)*(1+pd_tok))^{n}*IF({n}>0,tk_pscale,1)", "#,##0.0")
            f_(T, f"{c}{R['inc']}", f"=({c}{R['pcost']}-$F{R['pcost']})+({c}{R['emb']}-emb_pct*{c}{R['rev']})", "#,##0.0")
            f_(T, f"{c}{R['net']}", f"={c}{R['aiRev']}-{c}{R['loss']}-{c}{R['inc']}", "#,##0.0")
            f_(T, f"{c}{R['npc']}", f"={c}{R['net']}/({c}{R['acad0']}+{c}{R['aec0']}+{c}{R['mfg0']})", "0.0%")
            f_(T, f"{c}{R['brk']}", f"=IFERROR(({c}{R['loss']}+{c}{R['inc']})/{c}{R['tasks']},\"n/m\")", "0.00")
            f_(T, f"{c}{R['chk']}", f"={c}{R['rev']}-({c}{R['base']}+{c}{R['aiRev']}+{c}{R['ps']})", "0.000")
            f_(T, f"{c}{R['share']}", f"=({c}{R['pcost']}+{c}{R['emb']})/PL!{c}{PB[s]['ngcogs']}", "0.0%")
    T.column_dimensions["A"].width = 70
    # ───────── PL ─────────
    P = W["PL"]
    f_(P, "A1", "PL — 損益（GAAP 為主；Non-GAAP 為公司自訂口徑，另列；US$M；EPS US$）。官方報告分部：單一營運與應報導分部；營收以產品家族揭露（AEC、AutoCAD 與 AutoCAD LT、MFG、其他產品；segments.json）。會計年度截止 1 月 31 日（FY2027＝2026-02 至 2027-01）。", bold=True)
    f_(P, "A2", "FY2024A–FY2026A 為實績（Hist 頁）；FY2027E＝9M 實績＋Q4E；FY2028E 起為模型（三情境 A／B／C 並列；非 GAAP 營業利益＝近四季＋增量利益率 × 營收增量（NTM 營收不計），成本率持平於 9M FY2027）。最下方為標準損益表（情境 B）。")
    cf = W["CF"]
    f_(cf, "A1", "CF — 現金流與 DCF（FCFF＝NOPAT＋折舊攤銷 − 資本支出＋營運資金流入；股票薪酬不加回，加回只作敏感度）。US$M；DCF 折現到評價日 2026-10-31（期中慣例），FY2027 欄為 Q4 FY2027 單季（第一期）。", bold=True)
    f_(cf, "A2", "FY2027 欄的自由現金流為全年（9M 實績＋Q4E）；DCF 現金流只用 Q4E。收支關卡＝FY2027–FY2031 自由現金流（FCFF＋非現金 SBC＋稅後淨利息）減股利（Autodesk 無股利）；工作單寫 FY2026–FY2030，FY2026 已是實績，順延一年（同 veeva/ 做法，README 決策紀錄）。")
    f_(cf, "A3", "收支關卡：FY2027–FY2031 自由現金流減股利合計（US$M；A／B／C 三情境；正值＝通過）")
    for s, c in zip(SC, "BCD"):
        f_(cf, f"{c}3", f"=C{CB[s]['gate']}", "#,##0")
    f_(cf, "A4", "預測期最低年末現金與投資（US$M；A／B／C）")
    for s, c in zip(SC, "BCD"):
        f_(cf, f"{c}4", f"=C{CB[s]['mincash']}", "#,##0")
    for s in SC:
        R, B_, C_ = PB[s], TB[s], CB[s]
        f_(P, f"A{R['title']}", f"{SCN_NAME[s]}：損益表（GAAP；US$M；EPS 為 US$）", bold=True)
        pl_labels = {"yr": "年度", "sub": "三大產品家族（AEC＋AutoCAD＋MFG）", "ps": "其他產品（M&E＋營運維護）", "rev": "營收", "g": "營收年增率", "chk": "檢查：三大家族＋其他產品 − 營收合計",
                     "core": "三大家族核心營收（命題子列；含侵蝕與 NTM，不含 AI 計價）", "airev": "AI 計價營收（命題子列；加價率 × 採用率）", "chk2": "檢查：命題子列（核心＋AI 計價）− 三大家族營收",
                     "segaec": "營收：AEC（官方產品家族；AI 計價與 NTM 依占比分攤）", "segacad": "營收：AutoCAD 與 AutoCAD LT（官方產品家族）", "segmfg": "營收：MFG（官方產品家族）",
                     "chk3": "檢查：AEC＋AutoCAD＋MFG − 三大家族營收", "nt": "NTM 營收效果（命題子列；FY2027 為已含於實績的墊高，FY2028 起為逆風）",
                     "cogs": "營業成本（GAAP）", "gp": "毛利（GAAP）", "gm": "毛利率（GAAP）", "opx": "營業費用（GAAP，含重組）", "ebit": "營業利益（GAAP）",
                     "ebitm": "營業利益率（GAAP）", "oth": "其他收入（淨利息與其他）", "pt": "稅前利益", "tax": "所得稅", "ni": "稅後淨利（GAAP）", "nim": "淨利率（GAAP）",
                     "eps": "EPS（GAAP 稀釋，US$）", "nig": "淨利年增率", "sh": "稀釋股數（百萬股；年平均）", "she": "期末稀釋股數（百萬股；EPS 口徑）",
                     "ngcogs": "非 GAAP 營業成本（含增量 AI 推論）", "ngopx": "非 GAAP 營業費用", "ngop": "非 GAAP 營業利益（公司口徑）", "ngopm": "非 GAAP 營業利益率",
                     "sbc": "股票薪酬", "adj": "非 GAAP 調節其他項（無形資產攤銷、重組與併購費用）", "restr": "重組與併購費用（Q4 FY2027）", "ngeps": "非 GAAP 稀釋 EPS（US$）",
                     "inf": "增量 AI 推論成本（已含於非 GAAP 營業成本）"}
        for k, lab in pl_labels.items():
            f_(P, f"A{R[k]}", lab)
        hist_col = {2024: "C", 2025: "D", 2026: "E"}
        for y in YEARS:
            c = YC[y]
            pc = YC[y - 1] if y > 2024 else None
            f_(P, f"{c}{R['yr']}", f"FY{y}{'A' if y <= 2026 else 'E'}", bold=True)
            hs = {2024: "24", 2025: "25", 2026: "26"}.get(y)
            if y <= 2026:
                H_ = lambda k: f"h_{k}_{hs}"
                f_(P, f"{c}{R['sub']}", f"={H_('sub')}", "#,##0.0")
                f_(P, f"{c}{R['ps']}", f"={H_('ps')}", "#,##0.0")
                for k_, hk_ in (("segaec", "aec"), ("segacad", "acad"), ("segmfg", "mfg")):
                    f_(P, f"{c}{R[k_]}", f"={H_(hk_)}", "#,##0.0")
                f_(P, f"{c}{R['cogs']}", f"={H_('cogs')}", "#,##0.0")
                f_(P, f"{c}{R['ebit']}", f"={H_('oi')}", "#,##0.0")
                f_(P, f"{c}{R['opx']}", f"={c}{R['gp']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['pt']}", f"={H_('pt')}", "#,##0.0")
                f_(P, f"{c}{R['oth']}", f"={c}{R['pt']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['tax']}", f"={H_('tx')}", "#,##0.0")
                f_(P, f"{c}{R['ni']}", f"={H_('ni')}", "#,##0.0")
                f_(P, f"{c}{R['sh']}", f"={H_('dsh')}", "#,##0.0")
                f_(P, f"{c}{R['eps']}", f"={H_('eps')}", "0.00")
                f_(P, f"{c}{R['sbc']}", f"={H_('sbc')}", "#,##0.0")
                f_(P, f"{c}{R['ngop']}", f"={H_('ngoi')}", "#,##0.0")
                for k in ("core", "airev", "chk2", "restr", "nt"):
                    f_(P, f"{c}{R[k]}", "n/a" if k != "restr" else "未找到")
                for k in ("ngcogs", "ngopx", "adj", "inf"):
                    f_(P, f"{c}{R[k]}", "未找到")
                f_(P, f"{c}{R['ngeps']}", f"={H_('ngeps')}", "0.00")
                f_(P, f"{c}{R['she']}", "未找到")
                f_(P, f"{c}{R['gp']}", f"={c}{R['rev']}-{c}{R['cogs']}", "#,##0.0")
            elif y == 2027:
                f_(P, f"{c}{R['sub']}", f"=Thesis!{c}{B_['sub']}", "#,##0.0")
                f_(P, f"{c}{R['ps']}", f"=Thesis!{c}{B_['ps']}", "#,##0.0")
                f_(P, f"{c}{R['core']}", f"=Thesis!{c}{B_['base']}", "#,##0.0")
                _tot = f"(Thesis!{c}{B_['acad']}+Thesis!{c}{B_['aec']}+Thesis!{c}{B_['mfg']})"
                for k_, tk_ in (("segaec", "aec"), ("segacad", "acad")):
                    f_(P, f"{c}{R[k_]}", f"=Thesis!{c}{B_[tk_]}/{_tot}*{c}{R['sub']}", "#,##0.0")
                f_(P, f"{c}{R['segmfg']}", f"={c}{R['sub']}-{c}{R['segaec']}-{c}{R['segacad']}", "#,##0.0")
                f_(P, f"{c}{R['nt']}", f"=Thesis!{c}{B_['nt']}", "#,##0.0")
                f_(P, f"{c}{R['airev']}", f"=Thesis!{c}{B_['aiRev']}", "#,##0.0")
                f_(P, f"{c}{R['chk2']}", f"={c}{R['core']}+{c}{R['airev']}-{c}{R['sub']}", "0.000")
                f_(P, f"{c}{R['cogs']}", f"=h_cogs_9m27+Q4E!B{Q4['cogs']}", "#,##0.0")
                f_(P, f"{c}{R['ebit']}", f"=h_oi_9m27+Q4E!B{Q4['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['opx']}", f"={c}{R['gp']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['gp']}", f"={c}{R['rev']}-{c}{R['cogs']}", "#,##0.0")
                f_(P, f"{c}{R['oth']}", f"=(h_pt_9m27-h_oi_9m27)+Q4E!B{Q4['oth']}", "#,##0.0")
                f_(P, f"{c}{R['pt']}", f"={c}{R['ebit']}+{c}{R['oth']}", "#,##0.0")
                f_(P, f"{c}{R['tax']}", f"=h_tx_9m27+Q4E!B{Q4['tax']}", "#,##0.0")
                f_(P, f"{c}{R['ni']}", f"={c}{R['pt']}-{c}{R['tax']}", "#,##0.0")
                f_(P, f"{c}{R['she']}", "=sh_eps0", "#,##0.0")
                f_(P, f"{c}{R['sh']}", "=(3*h_dsh_9m27+sh_eps0)/4", "#,##0.0")
                f_(P, f"{c}{R['eps']}", f"=h_eps_9m27+Q4E!B{Q4['eps']}", "0.00")
                f_(P, f"{c}{R['ngop']}", f"=h_ngoi_9m27+Q4E!B{Q4['ngop']}", "#,##0.0")
                f_(P, f"{c}{R['ngcogs']}", f"=h_ngcogs_9m27+Q4E!B{Q4['ngcogs']}", "#,##0.0")
                f_(P, f"{c}{R['ngopx']}", f"=h_ngopx_9m27+Q4E!B{Q4['ngopx']}", "#,##0.0")
                f_(P, f"{c}{R['sbc']}", f"=h_sbc_9m27+Q4E!B{Q4['sbc']}", "#,##0.0")
                f_(P, f"{c}{R['restr']}", f"=Q4E!B{Q4['restr']}", "#,##0.0")
                f_(P, f"{c}{R['adj']}", f"={c}{R['ngop']}-{c}{R['ebit']}-{c}{R['sbc']}-{c}{R['restr']}", "#,##0.0")
                f_(P, f"{c}{R['ngeps']}", f"=h_ngeps_9m27+Q4E!B{Q4['ngeps']}", "0.00")
                f_(P, f"{c}{R['inf']}", 0, "#,##0.0")
            else:
                n_ = f"Thesis!{c}{B_['n']}"
                f_(P, f"{c}{R['sub']}", f"=Thesis!{c}{B_['sub']}", "#,##0.0")
                f_(P, f"{c}{R['ps']}", f"=Thesis!{c}{B_['ps']}", "#,##0.0")
                f_(P, f"{c}{R['core']}", f"=Thesis!{c}{B_['base']}", "#,##0.0")
                _tot = f"(Thesis!{c}{B_['acad']}+Thesis!{c}{B_['aec']}+Thesis!{c}{B_['mfg']})"
                for k_, tk_ in (("segaec", "aec"), ("segacad", "acad")):
                    f_(P, f"{c}{R[k_]}", f"=Thesis!{c}{B_[tk_]}/{_tot}*{c}{R['sub']}", "#,##0.0")
                f_(P, f"{c}{R['segmfg']}", f"={c}{R['sub']}-{c}{R['segaec']}-{c}{R['segacad']}", "#,##0.0")
                f_(P, f"{c}{R['nt']}", f"=Thesis!{c}{B_['nt']}", "#,##0.0")
                f_(P, f"{c}{R['airev']}", f"=Thesis!{c}{B_['aiRev']}", "#,##0.0")
                f_(P, f"{c}{R['chk2']}", f"={c}{R['core']}+{c}{R['airev']}-{c}{R['sub']}", "0.000")
                f_(P, f"{c}{R['inf']}", f"=Thesis!{c}{B_['inc']}", "#,##0.0")
                f_(P, f"{c}{R['ngcogs']}", f"=ng_cogs*{c}{R['rev']}+{c}{R['inf']}", "#,##0.0")
                f_(P, f"{c}{R['ngop']}", f"=h_ngoi_ltm+inc_m*({c}{R['rev']}-{c}{R['nt']}-h_rev_ltm)-{c}{R['inf']}", "#,##0.0")
                f_(P, f"{c}{R['ngopx']}", f"={c}{R['rev']}-{c}{R['ngcogs']}-{c}{R['ngop']}", "#,##0.0")
                f_(P, f"{c}{R['sbc']}", f"=h_sbc_ltm+sbc_inc*({c}{R['rev']}-h_rev_ltm)", "#,##0.0")
                f_(P, f"{c}{R['adj']}", f"=am_{y-2000}+oadj_pct*{c}{R['rev']}", "#,##0.0")
                f_(P, f"{c}{R['restr']}", 0, "#,##0.0")
                f_(P, f"{c}{R['ebit']}", f"={c}{R['ngop']}-{c}{R['sbc']}-{c}{R['adj']}", "#,##0.0")
                f_(P, f"{c}{R['cogs']}", f"={c}{R['ngcogs']}+cogs_adj_sh*({c}{R['sbc']}+{c}{R['adj']})", "#,##0.0")
                f_(P, f"{c}{R['gp']}", f"={c}{R['rev']}-{c}{R['cogs']}", "#,##0.0")
                f_(P, f"{c}{R['opx']}", f"={c}{R['gp']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['oth']}", f"=int_y*CF!{pc}{C_['cash']}-kd_pre*debt_0", "#,##0.0")
                f_(P, f"{c}{R['pt']}", f"={c}{R['ebit']}+{c}{R['oth']}", "#,##0.0")
                f_(P, f"{c}{R['tax']}", f"=MAX(0,{c}{R['pt']})*tax", "#,##0.0")
                f_(P, f"{c}{R['ni']}", f"={c}{R['pt']}-{c}{R['tax']}", "#,##0.0")
                f_(P, f"{c}{R['she']}", f"={pc}{R['she']}+({c}{R['sbc']}-CF!{c}{C_['bb']})/(px*(1+ke)^({n_}-0.5))", "#,##0.00")
                f_(P, f"{c}{R['sh']}", f"=AVERAGE({pc}{R['she']},{c}{R['she']})", "#,##0.00")
                f_(P, f"{c}{R['eps']}", f"={c}{R['ni']}/{c}{R['sh']}", "0.00")
                f_(P, f"{c}{R['ngeps']}", f"=({c}{R['ngop']}+{c}{R['oth']})*(1-tax)/{c}{R['sh']}", "0.00")
            f_(P, f"{c}{R['rev']}", f"={c}{R['sub']}+{c}{R['ps']}", "#,##0.0")
            f_(P, f"{c}{R['chk']}", f"={c}{R['sub']}+{c}{R['ps']}-" + (f"h_rev_{hs}" if hs else f"{c}{R['rev']}"), "0.000")
            f_(P, f"{c}{R['chk3']}", f"={c}{R['segaec']}+{c}{R['segacad']}+{c}{R['segmfg']}-{c}{R['sub']}", "0.000")
            if y > 2024:
                f_(P, f"{c}{R['g']}", f"={c}{R['rev']}/{pc}{R['rev']}-1", "0.0%")
                f_(P, f"{c}{R['nig']}", f'=IF({pc}{R["ni"]}<=0,"n/m",{c}{R["ni"]}/{pc}{R["ni"]}-1)', "0.0%")
            else:
                f_(P, f"{c}{R['g']}", "n/m")
                f_(P, f"{c}{R['nig']}", "n/m")
            f_(P, f"{c}{R['gm']}", f"={c}{R['gp']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['ebitm']}", f"={c}{R['ebit']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['nim']}", f"={c}{R['ni']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['ngopm']}", f"={c}{R['ngop']}/{c}{R['rev']}", "0.0%")
        # 修正：FY2024 的 g（無 FY2022 數）已為 n/m
        # ── CF 區塊 ──
        f_(cf, f"A{C_['title']}", f"{SCN_NAME[s]}：現金流與 DCF（US$M）", bold=True)
        cl = {"yr": "年度", "rev": "營收", "gr": "營收年增率", "ebit": "營業利益（GAAP）", "tax": "稅率", "nopat": "NOPAT＝EBIT ×（1 − 稅率）（EBIT 為負時不課稅）", "da": "＋折舊與攤銷（含購入無形資產攤銷）",
              "cx": "− 資本支出（含資本化軟體）", "wc": "＋營運資金流入（遞延營收等）", "sbcab": "＋股票薪酬加回（預設 0）", "fcff": "＝無槓桿自由現金流（FCFF；SBC 費用化）",
              "int": "稅後其他收入（現金收益）", "fcf": "自由現金流（現金口徑近似）＝FCFF＋非現金 SBC＋稅後其他收入", "bb": "回購", "cash": "年末現金與投資",
              "t": "折現時點（自評價日，年；期中）", "cf": "DCF 現金流（FY2027 欄＝Q4 FY2027 單季）", "df": "折現因子", "pv": "現值",
              "spv": "明確期現值合計", "n33": "FY2033 NOPAT × (1＋g)（即 FY2034 NOPAT）", "tv": "終值", "tvdf": "終值折現因子", "tvpv": "終值現值", "ev": "企業價值 EV",
              "nc": "＋淨現金（現金與有價證券＋策略性投資 − 債務本金）", "eq": "股權價值", "shv": "評價股數（百萬股；含 RSU 扣預期沒收與選擇權）", "ps0": "每股價值（評價日，US$）",
              "ps1": "每股價值（目標時點，US$）", "tvsh": "終值占 EV", "gate": "收支關卡：FY2027–FY2031 自由現金流減股利合計（US$M）", "mincash": "預測期最低年末現金與投資（US$M）",
              "sbcpv": "對照：SBC 稅後現值（含終值；每股，US$，目標時點）"}
        for k, lab in cl.items():
            f_(cf, f"A{C_[k]}", lab)
        for y in range(2027, 2034):
            c = YC[y]
            pc = YC[y - 1] if y > 2027 else None
            f_(cf, f"{c}{C_['yr']}", f"FY{y}{'（Q4 單季）' if y == 2027 else 'E'}", bold=True)
            f_(cf, f"{c}{C_['rev']}", f"=PL!{c}{R['rev']}", "#,##0.0")
            f_(cf, f"{c}{C_['gr']}", f"=PL!{c}{R['g']}", "0.0%")
            f_(cf, f"{c}{C_['tax']}", "=tax", "0.0%")
            if y == 2027:
                for k, qk in (("ebit", "ebit"), ("nopat", "nopat"), ("da", "da"), ("cx", "cx"), ("wc", "nwc"), ("fcff", "fcff")):
                    f_(cf, f"{c}{C_[k]}", f"=Q4E!B{Q4[qk]}", "#,##0.0")
                f_(cf, f"{c}{C_['sbcab']}", f"=sbc_ab*Q4E!B{Q4['sbc']}", "#,##0.0")
                f_(cf, f"{c}{C_['int']}", f"=Q4E!B{Q4['oth']}*(1-IF(Q4E!B{Q4['pt']}>0,tax,0))", "#,##0.0")
                f_(cf, f"{c}{C_['fcf']}", f"=(h_cfo_9m27-h_ppe_9m27-h_capsw_9m27)+Q4E!B{Q4['fcf']}", "#,##0.0")
                f_(cf, f"{c}{C_['bb']}", "=bb_q4", "#,##0.0")
                f_(cf, f"{c}{C_['cash']}", f"=Q4E!B{Q4['cash']}", "#,##0.0")
                f_(cf, f"{c}{C_['t']}", "=((DATE(2027,1,31)-val_date)/365)/2", "0.000")
                f_(cf, f"{c}{C_['cf']}", f"={c}{C_['fcff']}", "#,##0.0")
            else:
                f_(cf, f"{c}{C_['ebit']}", f"=PL!{c}{R['ebit']}", "#,##0.0")
                f_(cf, f"{c}{C_['nopat']}", f"=IF({c}{C_['ebit']}>0,{c}{C_['ebit']}*(1-{c}{C_['tax']}),{c}{C_['ebit']})", "#,##0.0")
                f_(cf, f"{c}{C_['da']}", f"=dep_pct*{c}{C_['rev']}+am_{y-2000}", "#,##0.0")
                f_(cf, f"{c}{C_['cx']}", f"=cx_pct*{c}{C_['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['wc']}", f"=nwc_k*({c}{C_['rev']}-{pc}{C_['rev']})", "#,##0.0")
                f_(cf, f"{c}{C_['sbcab']}", f"=sbc_ab*PL!{c}{R['sbc']}", "#,##0.0")
                f_(cf, f"{c}{C_['fcff']}", f"={c}{C_['nopat']}+{c}{C_['da']}-{c}{C_['cx']}+{c}{C_['wc']}+{c}{C_['sbcab']}", "#,##0.0")
                f_(cf, f"{c}{C_['int']}", f"=PL!{c}{R['oth']}*(1-IF(PL!{c}{R['pt']}>0,tax,0))", "#,##0.0")
                f_(cf, f"{c}{C_['fcf']}", f"={c}{C_['fcff']}+(1-sbc_ab)*PL!{c}{R['sbc']}+{c}{C_['int']}", "#,##0.0")
                f_(cf, f"{c}{C_['bb']}", f"=bb_pct*{c}{C_['fcf']}", "#,##0.0")
                f_(cf, f"{c}{C_['cash']}", f"={pc}{C_['cash']}+{c}{C_['fcf']}-{c}{C_['bb']}", "#,##0.0")
                f_(cf, f"{c}{C_['t']}", f"=(DATE(2027,1,31)-val_date)/365+mid+{y - 2028}", "0.000")
                f_(cf, f"{c}{C_['cf']}", f"={c}{C_['fcff']}", "#,##0.0")
            f_(cf, f"{c}{C_['df']}", f"=1/(1+wacc)^{c}{C_['t']}", "0.0000")
            f_(cf, f"{c}{C_['pv']}", f"={c}{C_['cf']}*{c}{C_['df']}", "#,##0.0")
        X = lambda k: f"C{C_[k]}"
        f_(cf, X("spv"), f"=SUM(F{C_['pv']}:L{C_['pv']})", "#,##0.0")
        f_(cf, X("n33"), f"=L{C_['nopat']}*(1+g_tv)", "#,##0.0")
        f_(cf, X("tv"), f"=IF(tv_alt=1,L{C_['fcff']}*(1+g_tv)/(wacc-g_tv),{X('n33')}*(1-g_tv/ronic)/(wacc-g_tv))", "#,##0.0")
        f_(cf, X("tvdf"), "=1/(1+wacc)^((DATE(2027,1,31)-val_date)/365+6)", "0.0000")
        f_(cf, X("tvpv"), f"={X('tv')}*{X('tvdf')}", "#,##0.0")
        f_(cf, X("ev"), f"={X('spv')}+{X('tvpv')}", "#,##0.0")
        f_(cf, X("nc"), "=cash_0-acq_cash+strat_inv-debt_0", "#,##0.0")
        f_(cf, X("eq"), f"={X('ev')}+{X('nc')}", "#,##0.0")
        f_(cf, X("shv"), "=sh_val", "0.000")
        f_(cf, X("ps0"), f"={X('eq')}/{X('shv')}", "0.00")
        f_(cf, X("ps1"), f"={X('ps0')}*(1+ke)^t_tgt", "0.00")
        f_(cf, X("tvsh"), f"={X('tvpv')}/{X('ev')}", "0.0%")
        f_(cf, X("gate"), f"=SUM(F{C_['fcf']}:J{C_['fcf']})", "#,##0.0")
        f_(cf, X("mincash"), f"=MIN(F{C_['cash']}:L{C_['cash']})", "#,##0.0")
        f_(cf, X("sbcpv"), f"=((SUMPRODUCT(PL!G{R['sbc']}:L{R['sbc']},G{C_['df']}:L{C_['df']})+Q4E!B{Q4['sbc']}*F{C_['df']})*(1-tax)"
                           f"+PL!L{R['sbc']}*(1+g_tv)*(1-tax)*(1-g_tv/ronic)/(wacc-g_tv)*{X('tvdf')})/{X('shv')}*(1+ke)^t_tgt", "0.00")
    cf.column_dimensions["A"].width = 62
    P.column_dimensions["A"].width = 58
    # 標準損益表（情境 B；HTML 用）
    S0 = SIS
    f_(P, f"A{S0['title']}", "標準損益表（情境 B 基準；GAAP；US$M；EPS US$；FY2024A–FY2026A 實績、FY2027E 起預測）。GAAP 為主，Non-GAAP 為公司自訂口徑（排除股票薪酬、收購攤銷、重組等），列於最後兩列。", bold=True)
    rb = PB["B"]
    sis_map = [("rev", "營收", "rev", "#,##0.0"), ("g", "營收年增率", "g", "0.0%"), ("cogs", "營業成本", "cogs", "#,##0.0"), ("gp", "毛利", "gp", "#,##0.0"),
               ("gm", "毛利率", "gm", "0.0%"), ("opx", "營業費用", "opx", "#,##0.0"), ("ebit", "營業利益", "ebit", "#,##0.0"), ("ebitm", "營業利益率", "ebitm", "0.0%"),
               ("oth", "其他收入", "oth", "#,##0.0"), ("pt", "稅前利益", "pt", "#,##0.0"), ("tax", "所得稅", "tax", "#,##0.0"), ("ni", "淨利", "ni", "#,##0.0"),
               ("nim", "淨利率", "nim", "0.0%"), ("eps", "EPS（GAAP 稀釋，US$）", "eps", "0.00"), ("nig", "淨利年增率", "nig", "0.0%"),
               ("ngeps", "非 GAAP EPS（公司口徑，US$）", "ngeps", "0.00"), ("ngop", "非 GAAP 營業利益（公司口徑）", "ngop", "#,##0.0"), ("ngopm", "非 GAAP 營業利益率", "ngopm", "0.0%")]
    f_(P, f"A{S0['yr']}", "年度")
    for y in YEARS:
        c = YC[y]
        f_(P, f"{c}{S0['yr']}", f"=PL!{c}{rb['yr']}", bold=True)
    for k, lab, src, nf in sis_map:
        f_(P, f"A{S0[k]}", lab)
        for y in YEARS:
            c = YC[y]
            f_(P, f"{c}{S0[k]}", f"={c}{rb[src]}", nf)
    # ───────── Val ─────────
    V = W["Val"]
    VKEYS = ["tpdcf", "tpcomp", "tp", "px", "cons", "up", "upc", "updcf", "tier", "rec_val", "gatev", "gatechk", "rec", "per", "gate_all", "tvsh2", "bdist", "uattr", "dep", "scen", "perel",
             "gap", "gap_sbc", "gap_time", "gap_lev", "gap_mult", "ab_ps0", "ab_tp", "ab_up", "pe_now", "san_dcf", "san_ev", "san_rec", "san_g", "san_m27", "san_diag",
             "tc_ebit", "tc_ord", "tc_flag", "tc_fcff", "g13_sbc", "g13_flag"]
    VR = {k: 6 + i for i, k in enumerate(VKEYS)}
    vw0 = VR["g13_flag"] + 3
    vw = {k: vw0 + 1 + i for i, k in enumerate(["rf", "beta", "erp", "ke", "kd", "tax", "mc", "wd", "wacc", "g", "ronic", "sh_basic", "rsu", "opt", "sh_val"])}
    VR["wacc_hdr"] = vw0
    d0 = vw["sh_val"] + 3
    VR["dcf_hdr"] = d0
    dsum_keys = ["spv", "tvpv", "ev", "nc", "eq", "shv", "ps0", "ps1", "tvsh"]
    VR["dsum0"] = d0 + 2
    c0 = VR["dsum0"] + len(dsum_keys) + 2
    VR["cmp_hdr"] = c0
    cmp_keys = ["rev26", "rev27", "wt", "ttm", "ps", "shs", "cmpps", "eps27", "eps28", "w27", "ntm"]
    VR["cmp0"] = c0 + 2
    p0 = VR["cmp0"] + len(cmp_keys) + 2
    VR["peer_hdr"] = p0
    VR["peer0"] = p0 + 2
    f_(V, "A1", tf("Val — 目標價（股價基準日＋12 個月＝", ("tp_date", "yyyy-mm-dd"), "）＝DCF ", ("w_dcf", "0%"), "＋Comparable ", ("1-w_dcf", "0%"), "（情境 A／B／C 依權重加權）"))
    f_(V, "A2", "DCF：FCFF（NOPAT＋折舊攤銷 − 資本支出＋營運資金流入；股票薪酬不加回）以 WACC 折現到評價日（期中慣例），終值＝NOPAT(FY2034) ×(1 − g ÷ RONIC)÷(WACC − g)，視為 FY2033 年底的價值（折現年數＝評價日到 FY2033 年底；明確期各年期中折現），再以 ke 推到目標時點。")
    f_(V, "A3", tf(f"Comparable 主腿：同業中位 P/S（{HI.PP_N} 家，價格日 {HI.PPD}；最舊同業資料日 ", ("ps_peer_date", "yyyy-mm-dd"), f"，逾期 {HI.PP['n_stale']} 家，見 Recon 第 4 節）× 相對倍數係數（P/S 與 PSG 兩讀數幾何平均，夾在歷史範圍）× ADSK 目標時點 TTM 營收（FY2027／FY2028 依日數加權）÷ 基本流通股數（股權口徑，無少數股權；淨負債約 22 億美元未扣，見 Val 落差分解 3）。主腿用 P/S 是為了與 P/S／PSG 相對值同口徑（工作單 G6）；單一分部，不做分部加總。"))
    f_(V, "A4", "結論", bold=True)
    for j, h in enumerate(["項目", "數值", "對照", "對照", "說明"], 1):
        f_(V, f"{L_(j)}5", h, bold=True, fill=HDR)

    def vr(k, label, fb=None, nf=None, fc=None, fd=None, fe=None, nfc=None, nfd=None):
        r_ = VR[k]
        f_(V, f"A{r_}", label)
        if fb is not None:
            f_(V, f"B{r_}", fb, nf)
        if fc is not None:
            f_(V, f"C{r_}", fc, nfc or nf)
        if fd is not None:
            f_(V, f"D{r_}", fd, nfd or nf)
        if fe is not None:
            f_(V, f"E{r_}", fe)
    cmpr = {k: VR["cmp0"] + i for i, k in enumerate(cmp_keys)}
    vr("tpdcf", "DCF 目標價（情境加權）", "=" + "+".join(f"tp_w{s}*CF!C{CB[s]['ps1']}" for s in SC), "0.00", fe="情境權重 25／50／25")
    vr("tpcomp", "Comparable 目標價（同業 P/S 中位數法；情境加權）", "=" + "+".join(f"tp_w{s}*{c}{cmpr['cmpps']}" for s, c in zip(SC, "BCD")), "0.00")
    vr("tp", "目標價（DCF 與 Comparable 加權）", f"=w_dcf*B{VR['tpdcf']}+(1-w_dcf)*B{VR['tpcomp']}", "0.00", fe=tf("DCF 權重 ", ("w_dcf", "0%"), "、Comparable ", ("1-w_dcf", "0%")))
    vr("px", "現價", "=px", "0.00", fe=tf("股價基準日 ", ("px_date", "yyyy-mm-dd"), "（共用現價檔，來源見 In 頁）"))
    vr("cons", "賣方平均目標價（只作對照）", "=c_tp", "0.00", fe="StockAnalysis 統計頁 2026-12-05，36 位；Interested-party，只作對照")
    vr("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", "+0.0%;-0.0%")
    vr("upc", "上檔空間：Comparable 目標價", f"=B{VR['tpcomp']}/px-1", "+0.0%;-0.0%")
    vr("updcf", "上檔空間：DCF 目標價", f"=B{VR['tpdcf']}/px-1", "+0.0%;-0.0%")
    vr("tier", "上檔空間級距", "=" + tier_f(f"B{VR['up']}"))
    vr("rec_val", "估值評等（依加權目標價上檔空間；五級）", "=" + tier_f(f"B{VR['up']}"), fe="五級固定規則（原則第 24 條）：> +25% 買進、> +50% 強力買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空")
    vr("gatev", "入不敷出判定用：收支關卡（情境 B；FY2027–FY2031 自由現金流減股利合計，US$M）", f"=CF!C{CB['B']['gate']}", "#,##0", fe="＝CF 頁收支關卡（情境 B）；負值＝入不敷出")
    vr("gatechk", "收支關卡判定", f'=IF(B{VR["gatev"]}>=0,"通過（FY2027–FY2031 自由現金流減股利合計為正）","不通過（資金缺口，不得買進）")', fe="先看收支再看估值（原則第 63 條）；合計 ≥ 0 為通過")
    vr("rec", "投資建議", f'=IF(AND(B{VR["gatev"]}<0,OR(B{VR["rec_val"]}="買進",B{VR["rec_val"]}="強力買進")),"收支不足",B{VR["rec_val"]})', fe="收支關卡未過時不得為買進（原則第 63 條）")
    vr("per", "期間：折現期間（評價日起）／持有期間（股價基準日起）（年）", "=t_tgt", "0.00", "=t_hold", fe=tf("評價日 ", ("val_date", "yyyy-mm-dd"), " → 目標時點 ", ("tp_date", "yyyy-mm-dd"), "；上檔空間不是年化報酬"))
    vr("gate_all", "收支關卡：FY2027–FY2031 自由現金流減股利合計（US$M；情境 A／B／C）", f"=CF!C{CB['A']['gate']}", "#,##0", f"=CF!C{CB['B']['gate']}", f"=CF!C{CB['C']['gate']}")
    vr("tvsh2", "DCF 終值占 EV（情境 A／B／C；超過約 80% 標示）", f"=CF!C{CB['A']['tvsh']}", "0.0%", f"=CF!C{CB['B']['tvsh']}", f"=CF!C{CB['C']['tvsh']}",
       fe=f'=IF(MAX(B{VR["tvsh2"]}:D{VR["tvsh2"]})>0.8,"超過 80%：估值對永續成長與 WACC 高度敏感","未超過 80%")')
    vr("bdist", "距最近評等界線（百分點；上檔空間 − 界線）／最近界線", f"=MIN(ABS(B{VR['up']}-0.5),ABS(B{VR['up']}-0.25),ABS(B{VR['up']}+0.25),ABS(B{VR['up']}+0.5))*100", "0.0",
       f'=IF(ABS(B{VR["up"]}-0.5)=B{VR["bdist"]}/100,"+50%",IF(ABS(B{VR["up"]}-0.25)=B{VR["bdist"]}/100,"+25%",IF(ABS(B{VR["up"]}+0.25)=B{VR["bdist"]}/100,"−25%","−50%")))',
       fe=f'=IF(B{VR["bdist"]}<5,"距評等界線不足 5 個百分點：評等對輸入微小變動敏感，翻轉條件見 Recon 與 Sens","距評等界線 5 個百分點以上")')
    vr("uattr", "上檔空間三段歸因：DCF 貢獻／未調整 Comparable 貢獻（係數＝1）／相對倍數調整", f"=w_dcf*B{VR['updcf']}", "+0.0%;-0.0%", f"=(1-w_dcf)*((B{VR['tpcomp']}/rel_mult)/px-1)",
       f"=B{VR['up']}-B{VR['uattr']}-C{VR['uattr']}", fe="相對倍數係數取 相對倍數歷史讀數的幾何平均基準（Derived，P/S 與 PSG 兩讀數幾何平均），第三項即其貢獻；Sens 有 P/S 單讀數、PSG 單讀數、歷史低、歷史高四案")
    vr("dep", "加權目標價中 DCF／Comparable 各占的美元", f"=w_dcf*B{VR['tpdcf']}", "0.00", f"=(1-w_dcf)*B{VR['tpcomp']}")
    vr("scen", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$；情境 A／B／C）",
       f"=w_dcf*CF!C{CB['A']['ps1']}+(1-w_dcf)*B{cmpr['cmpps']}", "0.00", f"=w_dcf*CF!C{CB['B']['ps1']}+(1-w_dcf)*C{cmpr['cmpps']}", f"=w_dcf*CF!C{CB['C']['ps1']}+(1-w_dcf)*D{cmpr['cmpps']}",
       fe=f'=IF(ABS(tp_wA*B{VR["scen"]}+tp_wB*C{VR["scen"]}+tp_wC*D{VR["scen"]}-B{VR["tp"]})<0.005,"依情境權重加權後與加權目標價一致","與加權目標價不一致")')
    vr("perel", "現行相對倍數：ADSK 現價日 P/S ÷ 同業中位數／隱含重估（係數 ÷ 現行 − 1）", "=rel_ps_now", "0.00", "=rel_mult/B" + str(VR["perel"]) + "-1", nfc="+0.0%;-0.0%",
       fe=tf("ADSK 現價日 P/S 對同業中位數 ", ("rel_ps_now", "0.00"), " 倍；相對倍數係數基準 ", ("rel_mult", "0.00"), "（P/S 讀數 ", ("rm_ps", "0.00"), "、PSG 讀數 ", ("rm_psg", "0.00"), "，幾何平均，Derived）"))
    vr("gap", "DCF 與 Comparable 落差（每股，US$；Comparable − DCF，情境加權）", f"=B{VR['tpcomp']}-B{VR['tpdcf']}", "+0.00;-0.00", fe="以下四列公式分解（工作單 G2.8）")
    sbcw = "(" + "+".join(f"tp_w{s}*CF!C{CB[s]['sbcpv']}" for s in SC) + ")"
    vr("gap_sbc", "落差分解 1：股票薪酬（＝DCF 加回版 − DCF 標準版；DCF 費用化、Comparable 的 P/S 主腿不扣；SBC 稅後現值每股）", f"={sbcw}", "+0.00;-0.00",
       fe="股票薪酬項＝加回版 DCF 目標價 − 標準 DCF 目標價（工作單 G12 第 3 條）；P/S 主腿為股權口徑，不扣股票薪酬")
    vr("gap_time", "落差分解 2：時點（DCF 以 ke 推到目標時點；Comparable 直接用目標時點 TTM 營收）", "=0", "+0.00;-0.00", fe="兩法同為目標時點價，無時點落差；DCF 評價日價格另列於彙總表")
    vr("gap_lev", "落差分解 3：槓桿（DCF 於 EV 之上加淨現金並推到目標時點；P/S 主腿為股權口徑，不加淨現金）", "=-(cash_0-acq_cash+strat_inv-debt_0)/sh_val*(1+ke)^t_tgt", "+0.00;-0.00", fe="照 Adobe 樣板：槓桿項＝−淨現金 ÷ 評價股數 ×（1＋ke）^t_tgt。DCF 由 EV 加淨現金（現金與有價證券 − 併購現金＋策略性投資 − 債務本金 4,500；ADSK 為淨負債，故本項為正）得股權價值；Comparable 主腿以股權倍數（同業市值 ÷ 營收）直接得股權價值，不另扣淨負債（工作單 G12 第 3 條）")
    vr("gap_mult", "落差分解 4：倍數與成長（剩餘）＝落差 − 股票薪酬 − 時點 − 槓桿", f"=B{VR['gap']}-B{VR['gap_sbc']}-B{VR['gap_time']}-B{VR['gap_lev']}", "+0.00;-0.00",
       fe=tf("剩餘項：同業 P/S 中位數乘相對倍數係數所隱含的成長與利潤率，高於本模型以 WACC 折現的 FCFF 所隱含者。其中相對倍數由現行值 ", ("rel_ps_now", "0.00"), " 回到歷史基準 ", ("rel_mult", "0.00"), " 所隱含的重估（單獨點名）約 US$", (f"B{VR['tpcomp']}*(1-rel_ps_now/rel_mult)", "0.00"), "（Comparable 目標價 ×（1 − 現行值 ÷ 係數））"))
    ps0w = "(" + "+".join(f"tp_w{s}*CF!C{CB[s]['ps0']}" for s in SC) + ")"
    vr("ab_ps0", "對照：DCF（股票薪酬加回）每股價值，評價日（US$；情境加權；不進加權目標價）", f"={ps0w}+B{VR['gap_sbc']}/(1+ke)^t_tgt", "0.00",
       fe=tf("費用化讀數 ", (f"{ps0w}", "0.00"), " ＋ 股票薪酬稅後現值（含終值）折到評價日 ", (f"B{VR['gap_sbc']}/(1+ke)^t_tgt", "0.00"), "；股數不變（不計入 SBC 對股數的稀釋）"))
    vr("ab_tp", "對照：DCF（股票薪酬加回）目標價（US$；情境加權；不進加權目標價）", f"=B{VR['tpdcf']}+B{VR['gap_sbc']}", "0.00",
       fe=tf("DCF 目標價 ", (f"B{VR['tpdcf']}", "0.00"), " ＋ 股票薪酬稅後現值 ", (f"B{VR['gap_sbc']}", "0.00"), "（工作單 G5.3：只作對照，加權目標價仍用費用化的 DCF）"))
    vr("ab_up", "對照：DCF（股票薪酬加回）目標價相對現價", f"=B{VR['ab_tp']}/px-1", "+0.0%;-0.0%",
       fe=tf("費用化 DCF 相對現價 ", (f"B{VR['updcf']}", "+0.0%;-0.0%"), "；加回後仍與 Comparable ", (f"B{VR['tpcomp']}", "0.00"), " 差 ", (f"B{VR['tpcomp']}-B{VR['ab_tp']}", "0.00"), " 美元"))
    vr("pe_now", "現價隱含 P/E：現價 ÷ 本模型 NTM 非 GAAP EPS（目標時點，情境 B）", f"=px/C{cmpr['ntm']}", "0.0", fe="只作對照；EPS 用 Q4 稀釋加權股數，DCF 用含全數 RSU 的評價股數")
    vr("san_dcf", "合理性關卡 1（G3.3）：DCF 目標價 ÷ 現價（<25% 或 >4 倍須診斷）", f"=B{VR['tpdcf']}/px", "0.00", f'=IF(OR(B{VR["san_dcf"]}<0.25,B{VR["san_dcf"]}>4),"觸發","通過")')
    vr("san_ev", "合理性關卡 2：企業價值（情境 B，US$M；為負須診斷）", f"=CF!C{CB['B']['ev']}", "#,##0", f'=IF(B{VR["san_ev"]}<=0,"觸發","通過")')
    vr("san_rec", "合理性關卡 3：估值評等（強力買進或強力放空須診斷）", f"=B{VR['rec_val']}", "@", f'=IF(OR(B{VR["san_rec"]}="強力放空",B{VR["san_rec"]}="強力買進"),"觸發","通過")')
    vr("san_g", "合理性關卡 4：FY2027 總營收與非 GAAP 營業利益率對公司指引（Interested-party，只作對照）的最大差距（>10% 須診斷）", f"=MAX(ABS(PL!F{PB['B']['rev']}/g_rev27-1),ABS(PL!F{PB['B']['ngopm']}/g_ngm27-1))", "0.0%", f'=IF(B{VR["san_g"]}>0.1,"觸發","通過")')
    vr("san_m27", "對照：FY2027 自由現金流（模型，情境 B）對公司指引中點的差距（Interested-party；不入關卡）", f"=CF!F{CB['B']['fcf']}/g_fcf27-1", "+0.0%;-0.0%")
    vr("san_diag", "診斷結論", f'=IF(COUNTIF(C{VR["san_dcf"]}:C{VR["san_rec"]},"觸發")+IF(C{VR["san_g"]}="觸發",1,0)=0,"四項關卡皆通過：DCF 目標價為現價的 "&TEXT(B{VR["san_dcf"]},"0%")&"，EV 為正，評等 "&B{VR["rec_val"]}&"，FY2027 對指引最大差距 "&TEXT(B{VR["san_g"]},"0.0%")&"；DCF 目標價相對現價 "&TEXT(B{VR["updcf"]},"+0%;-0%")&"（SBC 費用化，稅後現值每股 US$"&TEXT(B{VR["gap_sbc"]},"0")&"，加回後 DCF 目標價 US$"&TEXT(B{VR["ab_tp"]},"0")&"，相對現價 "&TEXT(B{VR["ab_up"]},"+0%;-0%")&"，只作對照）；Comparable 目標價 US$"&TEXT(B{VR["tpcomp"]},"0")&" "&IF(B{VR["tpcomp"]}<B{VR["tpdcf"]},"低於","高於")&" DCF（相對倍數係數 "&TEXT(rel_mult,"0.00")&"，現行相對值 "&TEXT(rel_ps_now,"0.00")&"）；加權目標價距評等界線 "&TEXT(B{VR["bdist"]},"0")&" 個百分點","有關卡觸發：須先診斷輸入或口徑再發布（見 README）")')
    tcols = "BCD"
    vr("tc_ebit", "終值假設自洽檢查 1（DCF 標準規格 v1.1.4）：終值前最後一年（FY2033）EBIT（US$M；情境 A／B／C；為負＝終值假設不自洽）", f"=CF!L{CB['A']['ebit']}", "#,##0", f"=CF!L{CB['B']['ebit']}", f"=CF!L{CB['C']['ebit']}")
    vr("tc_ord", "終值假設自洽檢查 2：情境企業價值 EV（US$M；情境 A／B／C；排序須為 A ≥ B ≥ C）", f"=CF!C{CB['A']['ev']}", "#,##0", f"=CF!C{CB['B']['ev']}", f"=CF!C{CB['C']['ev']}")
    vr("tc_flag", "終值假設是否自洽（任一情境終值前 EBIT 為負，或情境 EV 排序不一致，顯示「終值假設不自洽」；只標示，不擋建置）",
       f'=IF(OR(MIN(B{VR["tc_ebit"]}:D{VR["tc_ebit"]})<0,NOT(AND(B{VR["tc_ord"]}>=C{VR["tc_ord"]},C{VR["tc_ord"]}>=D{VR["tc_ord"]}))),"終值假設不自洽：該情境 DCF 不作估值依據","終值假設自洽")', "@",
       fe="DCF 標準規格 v1.1.4 第 4 節；不自洽時成品與 HTML 估值章須標示並診斷")
    vr("tc_fcff", "終值前最後一年 FCFF ÷ NOPAT（情境 A／B／C；對照永續價值隱含的再投資：1 − g ÷ RONIC）", f"=CF!L{CB['A']['fcff']}/CF!L{CB['A']['nopat']}", "0.0%", f"=CF!L{CB['B']['fcff']}/CF!L{CB['B']['nopat']}", f"=CF!L{CB['C']['fcff']}/CF!L{CB['C']['nopat']}",
       fe=tf("永續價值公式隱含 FCFF÷NOPAT＝1 − g ÷ RONIC＝", ("1-g_tv/ronic", "0.0%"), "；本模型無延伸期，終值直接接 FY2033 年底，兩者的落差（FY2033 實際 FCFF 占 NOPAT 較高或較低）為明確期最後一年與永續期再投資水準的差，只標示"))
    vr("g13_sbc", "G13 量測：明確期最後一年（FY2033）股票薪酬占營收（現金流量表口徑，不含雇主薪資稅；情境 A／B／C）", f"=PL!L{PB['A']['sbc']}/PL!L{PB['A']['rev']}", "0.0%", f"=PL!L{PB['B']['sbc']}/PL!L{PB['B']['rev']}", f"=PL!L{PB['C']['sbc']}/PL!L{PB['C']['rev']}",
       fe=tf("近四季 ", ("h_sbc_ltm/h_rev_ltm", "0.0%"), "；FY2024／FY2025／FY2026 為 ", ("h_sbc_24/h_rev_24", "0.0%"), "／", ("h_sbc_25/h_rev_25", "0.0%"), "／", ("h_sbc_26/h_rev_26", "0.0%"), "（逐年下降）；工作單 G16 第 3 節第 1 條：高於 15% 才做延伸期收斂"))
    vr("g13_flag", "G13 是否適用（情境 B 明確期最後一年股票薪酬占營收 > 15%）", f'=IF(C{VR["g13_sbc"]}>0.15,"適用（須做延伸期）","不適用（情境 B 低於或等於 15%）")', "@",
       fe="基準 SBC 依 FY2024–FY2026 增量斜率延伸；近四季占比 8.7%，任一案例皆低於 15%")
    # WACC 區
    f_(V, f"A{vw0}", "折現率與資本結構（個股 DCF 標準規格第 2 節）", bold=True)
    rows_w = [("rf", "無風險利率 rf", "=rf", "0.00%"), ("beta", "β（Blume 調整後兩來源平均）", "=beta", "0.000"), ("erp", "股權風險溢酬 ERP", "=erp", "0.00%"),
              ("ke", "股權成本 ke＝rf＋β × ERP", "=rf+beta*erp", "0.00%"), ("kd", "稅後債務成本＝稅前票面（本金加權）×(1 − 稅率)", "=kd_pre*(1-tax)", "0.00%"), ("tax", "稅率", "=tax", "0.0%"),
              ("mc", "股權市值（現價 × 評價股數，US$M）", f"=px*B{vw['sh_val']}", "#,##0"), ("wd", "債務權重 D÷(D＋E)", f"=debt_0/(debt_0+B{vw['mc']})", "0.00%"),
              ("wacc", "WACC（含敏感度調整）", f"=(1-B{vw['wd']})*B{vw['ke']}+B{vw['wd']}*B{vw['kd']}+wacc_adj", "0.00%"), ("g", "永續成長率 g", "=g_tv", "0.0%"),
              ("ronic", "永續期 RONIC＝WACC＋差", f"=B{vw['wacc']}+ronic_sp", "0.00%"),
              ("sh_basic", "評價股數：流通股（10-Q 封面 2026-11-19，百萬股）", "=sh_basic", "0.000"),
              ("rsu", "評價股數：未歸屬 RSU 與 PSU（10-K 2026-01-31；扣預期沒收）", "=(rsu_dil+prsu)*(1-forfeit)", "0.000"),
              ("opt", "評價股數：選擇權庫藏股法淨增股數", "=opt_dil", "0.000"),
              ("sh_val", "評價股數合計（百萬股；股數口徑切換為 1 時改用最近一期稀釋加權股數）", f"=IF(sh_alt=1,sh_wd,B{vw['sh_basic']}+B{vw['rsu']}+B{vw['opt']})", "0.000")]
    for k, lab, fm, nf in rows_w:
        f_(V, f"A{vw[k]}", lab)
        f_(V, f"B{vw[k]}", fm, nf)
    addname(wb, "ke", f"Val!$B${vw['ke']}")
    addname(wb, "wacc", f"Val!$B${vw['wacc']}")
    addname(wb, "ronic", f"Val!$B${vw['ronic']}")
    addname(wb, "sh_val", f"Val!$B${vw['sh_val']}")
    # DCF 彙總
    f_(V, f"A{d0}", "DCF 彙總（三情境）", bold=True)
    for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"], 1):
        f_(V, f"{L_(j)}{d0 + 1}", h, bold=True, fill=HDR)
    dsum = {"spv": ("明確期現值合計（US$M）", "#,##0"), "tvpv": ("終值現值（US$M）", "#,##0"), "ev": ("企業價值 EV（US$M）", "#,##0"), "nc": ("淨現金（US$M）", "#,##0"),
            "eq": ("股權價值（US$M）", "#,##0"), "shv": ("評價股數（百萬股）", "0.000"), "ps0": ("每股價值：評價日（US$）", "0.00"), "ps1": ("每股價值：目標時點（US$）", "0.00"),
            "tvsh": ("終值占 EV", "0.0%")}
    for i, k in enumerate(dsum_keys):
        rr = VR["dsum0"] + i
        VR["dsum_" + k] = rr
        f_(V, f"A{rr}", dsum[k][0])
        for c, s in zip("BCD", SC):
            f_(V, f"{c}{rr}", f"=CF!C{CB[s][k]}", dsum[k][1])
    # Comparable 表
    f_(V, f"A{c0}", "Comparable 主腿（情境 A／B／C；同業中位 P/S × 相對倍數係數 × 目標時點 TTM 營收 ÷ 基本流通股數）；其後為 EPS 對照列（不進加權目標價）", bold=True)
    for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"], 1):
        f_(V, f"{L_(j)}{c0 + 1}", h, bold=True, fill=HDR)
    clab0 = {"rev26": ("FY2027E 營收（US$M）", "#,##0.0"), "rev27": ("FY2028E 營收（US$M）", "#,##0.0"), "wt": ("FY2027 權重＝((2027-01-31) − (目標時點 − 365 天)) ÷ 365", "0.000"),
             "ttm": ("目標時點 TTM 營收（US$M；日期加權）", "#,##0.0"), "ps": ("採用 P/S（同業中位 P/S × 相對倍數係數）", "0.00"), "shs": ("基本流通股數（百萬股；同業與歷史 P/S 的市值都用基本股數，故不用稀釋股數）", "0.000"),
             "cmpps": ("主腿每股價值（目標時點，US$）", "0.00")}
    clab = {"eps27": ("FY2028E 非 GAAP EPS（US$）", "0.00"), "eps28": ("FY2029E 非 GAAP EPS（US$）", "0.00"),
            "w27": ("FY2028 權重＝(2028-01-31 − 目標時點) ÷ 365", "0.000"), "ntm": ("目標時點 NTM 非 GAAP EPS（US$）", "0.00"),
            }
    clab.update(clab0)
    for i, k in enumerate(cmp_keys):
        f_(V, f"A{cmpr[k]}", clab[k][0])
    for k, r_ in cmpr.items():
        VR["c_" + k] = r_
    for c, s in zip("BCD", SC):
        f_(V, f"{c}{cmpr['eps27']}", f"=PL!G{PB[s]['ngeps']}", "0.00")
        f_(V, f"{c}{cmpr['eps28']}", f"=PL!H{PB[s]['ngeps']}", "0.00")
        f_(V, f"{c}{cmpr['w27']}", "=(DATE(2028,1,31)-tp_date)/365", "0.000")
        f_(V, f"{c}{cmpr['ntm']}", f"={c}{cmpr['w27']}*{c}{cmpr['eps27']}+(1-{c}{cmpr['w27']})*{c}{cmpr['eps28']}", "0.00")
        f_(V, f"{c}{cmpr['rev26']}", f"=PL!F{PB[s]['rev']}", "#,##0.0")
        f_(V, f"{c}{cmpr['rev27']}", f"=PL!G{PB[s]['rev']}", "#,##0.0")
        f_(V, f"{c}{cmpr['wt']}", "=(DATE(2027,1,31)-(tp_date-365))/365", "0.000")
        f_(V, f"{c}{cmpr['ttm']}", f"={c}{cmpr['wt']}*{c}{cmpr['rev26']}+(1-{c}{cmpr['wt']})*{c}{cmpr['rev27']}", "#,##0.0")
        f_(V, f"{c}{cmpr['ps']}", "=ps_peer*rel_mult", "0.00")
        f_(V, f"{c}{cmpr['shs']}", "=sh_basic", "0.000")   # v0.2（G1）：P/S 的市值＝收盤 × 基本流通股，換回每股也除基本流通股；DCF 仍用稀釋股數
        f_(V, f"{c}{cmpr['cmpps']}", f"={c}{cmpr['ps']}*{c}{cmpr['ttm']}/{c}{cmpr['shs']}", "0.00")
    # 同業表
    f_(V, f"A{p0}", f"同業 P/S（市值÷最新 TTM 營收；共用同業現價檔，價格日 {HI.PPD}；五家同業皆為美國 GAAP 申報人、美元計價）", bold=True)
    for j, h in enumerate(["同業", "P/S（倍）"], 1):
        f_(V, f"{L_(j)}{p0 + 1}", h, bold=True, fill=HDR)
    peers = [it for it in INP if it[0].startswith("psp_")]
    for i, it in enumerate(peers):
        f_(V, f"A{VR['peer0'] + i}", it[1].split("：")[1])
        f_(V, f"B{VR['peer0'] + i}", f"={it[0]}", "0.00")
    VR["peer_med"] = VR["peer0"] + len(peers)
    VR["peer_n"] = len(peers)
    f_(V, f"A{VR['peer_med']}", "中位數")
    f_(V, f"B{VR['peer_med']}", "=ps_peer", "0.00")
    f_(V, f"A{VR['peer_med'] + 1}", "ADSK 現價日 P/S（對照，不進中位數）")
    f_(V, f"B{VR['peer_med'] + 1}", "=adsk_ps_now", "0.00")
    VR["peer_hubs"] = VR["peer_med"] + 1
    # 方法對照（v0.2）：換一種讀法時的係數、Comparable、加權目標價、評等；全部公式，不進目標價
    a0 = VR["peer_hubs"] + 3
    VR["alt_hdr"] = a0
    f_(V, f"A{a0}", "方法對照：同業法換一種讀法，目標價與評等怎麼變（只作對照，不進加權目標價）", bold=True)
    for j, h in enumerate(["讀法", "係數", "Comparable（US$）", "加權（US$）", "對現價與評等"], 1):
        f_(V, f"{L_(j)}{a0 + 1}", h, bold=True, fill=HDR)
    _cmp = f"$B${VR['tpcomp']}"
    _she = f"(PL!G{PB['B']['she']}/PL!F{PB['B']['she']})"
    _xf = "MEDIAN(" + ",".join(it[0] for it in peers if it[0] != "psp_fig") + ")"
    alts = [("base", "方法對照：本版採用（兩讀數幾何平均，夾在歷史範圍）", "=rel_mult", f"={_cmp}"),
            ("raw", "方法對照：不夾在歷史範圍", "=rel_mult_raw", f"={_cmp}*rel_mult_raw/rel_mult"),
            ("ps", "方法對照：只用股價營收比歷史讀數（不看成長差）", "=rm_ps", f"={_cmp}*rm_ps/rel_mult"),
            ("cons", "方法對照：本公司成長率用賣方共識（v0.1 的係數）", "=SQRT(rm_ps*rm_psg_med*g_ntm_cons/g_ntm_peer)", f"={_cmp}*SQRT(rm_ps*rm_psg_med*g_ntm_cons/g_ntm_peer)/rel_mult"),
            ("xfig", "方法對照：同業去掉 Figma（係數同本版）", "=rel_mult", f"={_cmp}*{_xf}/ps_peer"),
            ("one", "方法對照：係數設 1（與同業同倍數）", "=1", f"={_cmp}/rel_mult"),
            ("low", "方法對照：係數取近 20 季最低", "=rm_min", f"={_cmp}*rm_min/rel_mult"),
            ("buyback", "方法對照：除以目標時點股數（假設的買回全部發生；係數同本版）", "=rel_mult", f"={_cmp}/{_she}")]
    for i, (k, lab, fk, fc_) in enumerate(alts):
        r_ = a0 + 2 + i
        VR["alt_" + k] = r_
        f_(V, f"A{r_}", lab)
        f_(V, f"B{r_}", fk, "0.000")
        f_(V, f"C{r_}", fc_, "0.00")
        f_(V, f"D{r_}", f"=w_dcf*$B${VR['tpdcf']}+(1-w_dcf)*C{r_}", "0.00")
        f_(V, f"E{r_}", f'=TEXT(D{r_}/px-1,"+0.0%;-0.0%")&"，"&' + tier_f(f"(D{r_}/px-1)"))
    r_ = a0 + 2 + len(alts)
    VR["alt_chk"] = r_
    f_(V, f"A{r_}", "成長比是否適用：ADSK／同業中位未來一年營收年增（任一方低於 2% 時應只用 P/S 讀數）")
    f_(V, f"B{r_}", "=g_ntm_co", "0.0%")
    f_(V, f"C{r_}", "=g_ntm_peer", "0.0%")
    f_(V, f"E{r_}", '=IF(MIN(g_ntm_co,g_ntm_peer)<0.02,"不適用：應改用只用 P/S 讀數的列","適用：兩邊都不低於 2%")')
    VR["alt_end"] = r_
    V.column_dimensions["A"].width = 76
    V.column_dimensions["E"].width = 90
    for c in "BCD":
        V.column_dimensions[c].width = 14
    # ───────── RevDCF ─────────
    RV = W["RevDCF"]
    RVA = revdcf(wb, RV, VR, vw)
    # ───────── Recon ─────────
    RCA = recon(wb, W["Recon"], VR, kreq, keyrow)
    # ───────── README ─────────
    inhash = hashlib.sha256(json.dumps([[str(x) for x in it] for it in INP] + [sorted((k, str(v)) for k, v in ov.items())] + [VERSION, hashlib.sha256(open(os.path.abspath(__file__), "rb").read() + open(os.path.join(HERE, "autodesk_inputs.py"), "rb").read()).hexdigest()], ensure_ascii=False).encode()).hexdigest()[:10]
    build_id = f"autodesk-{VERSION}-{inhash}"
    SENS = sens_sheet(wb, W["Sens"], sens, build_id, inhash)
    readme(wb, W["README"], build_id, VR, RVA, RCA, vw, SENS)
    # ───────── Sources ─────────
    sources(W["Sources"])
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    wb.save(out)
    json.dump({"VR": VR, "vw": vw, "RVA": RVA, "RCA": RCA, "SENS": SENS, "PB": PB, "CB": CB, "TB": TB, "SIS": SIS, "Q4": Q4, "SCN": SCNROW, "SCN_HDR": SCN_HDR, "keyrow": keyrow,
               "build_id": build_id}, open(os.environ.get("ROWMAP", out + ".rowmap.json"), "w"), ensure_ascii=False)
    return build_id


# ═════════════════════════════════════════════════════════════════════════════
def revdcf(wb, RV, VR, vw):
    CBB = CB["B"]
    f_(RV, "A1", "RevDCF — 反向 DCF：現價隱含什麼（一次只動一個驅動、其餘維持基準，反解到「現價」；全部為 Excel 公式，封閉解＋二分法）。本頁只讀 In、CF、Val 頁，無任何頁引用本頁，不影響目標價", bold=True)
    f_(RV, "A2", "讀法：以情境 B 路徑反解「情境 B 的 DCF 每股價值推到目標時點＝現價」（與目標價同一時點口徑：評價日每股價值 ×（1＋股權成本）^年數）。營業利益率與營收規模兩項只動 FY2029 起的營業利益（Q4 FY2027 與 FY2028 為錨點；折舊、資本支出、營運資金不變）；現價低於模型值時，「現價隱含」是把模型往下調到現價所需的幅度。")
    A = {}
    r = 4
    f_(RV, f"A{r}", "A. DCF（情境 B 路徑）：支持現價所需的企業價值", bold=True)
    r += 1
    for j, h in enumerate(["項目", "值", "說明"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1

    def kv(key, label, f, fmt, note=""):
        nonlocal r
        f_(RV, f"A{r}", label)
        f_(RV, f"B{r}", f, fmt)
        if note:
            f_(RV, f"C{r}", note)
        A[key] = r
        r += 1
    kv("px", "現價（美元）", "=px", "0.00")
    kv("v0", "支持現價所需的評價日每股價值（美元）", "=px/(1+ke)^t_tgt", "0.00", "＝現價 ÷（1＋股權成本）^目標時點年數")
    kv("sh", "評價股數（百萬股）", "=sh_val", "0.000")
    kv("oth", "淨現金（US$M；含策略性投資）", "=cash_0-acq_cash+strat_inv-debt_0", "#,##0.0")
    kv("evr", "支持現價所需的企業價值 EV（US$M）", f"=B{A['v0']}*B{A['sh']}-B{A['oth']}", "#,##0.0")
    kv("ev", "模型企業價值 EV（情境 B）", f"=CF!C{CBB['ev']}", "#,##0.0")
    kv("evx", "現價所需 EV 為模型的倍數", f"=B{A['evr']}/B{A['ev']}", "0.00")
    kv("v_b", "模型：情境 B 評價日每股價值（美元）", f"=(B{A['ev']}+B{A['oth']})/B{A['sh']}", "0.00")
    r += 1
    yh = r
    for j, h in enumerate(["項目（情境 B）", "Q4 FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032", "FY2033"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1
    Y = {}
    cols = ["F", "G", "H", "I", "J", "K", "L"]

    def yr(key, label, fn, fmt):
        nonlocal r
        f_(RV, f"A{r}", label)
        for i, vc in enumerate(cols):
            f_(RV, f"{L_(2 + i)}{r}", fn(vc, L_(2 + i)), fmt)
        Y[key] = r
        r += 1
    yr("rev", "營收（US$M；Q4 為單季）", lambda vc, c: f"=CF!{vc}{CBB['rev']}" if vc != "F" else f"=Q4E!B{Q4['rev']}", "#,##0.0")
    yr("ebit", "營業利益 EBIT（US$M；財報口徑）", lambda vc, c: f"=CF!{vc}{CBB['ebit']}", "#,##0.0")
    yr("m", "營業利益率", lambda vc, c: f"={c}{Y['ebit']}/{c}{Y['rev']}", "0.0%")
    yr("df", "折現因子", lambda vc, c: f"=CF!{vc}{CBB['df']}", "0.0000")
    yr("tvf", "終值係數（只在 FY2033：(1＋g)(1 − g ÷ RONIC) ÷ (WACC − g) ×終值折現因子；tv_alt＝1 時 (1＋g) ÷ (WACC − g)）",
       lambda vc, c: ("=IF(tv_alt=1,(1+g_tv)/(wacc-g_tv),(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv))*CF!C" + str(CBB["tvdf"])) if vc == "L" else "=0", "0.0000")
    yr("k", "每 1 美元營業利益對 EV 的貢獻（Q4 FY2027 與 FY2028 為錨點不動，記 0）", lambda vc, c: "=0" if vc in ("F", "G") else f"=(1-tax)*({c}{Y['df']}+{c}{Y['tvf']})", "0.0000")
    r += 1
    f_(RV, f"A{r}", "(a) 現價隱含的預測期營業利益率（FY2029–FY2033 統一一個營業利益率；營收、折舊、資本支出、營運資金不變）", bold=True)
    r += 1
    kv("S", "營收 × 貢獻係數合計（US$M）", f"=SUMPRODUCT(B{Y['rev']}:H{Y['rev']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("E0", "與 FY2029 起營業利益無關的 EV（US$M）", f"=B{A['ev']}-SUMPRODUCT(B{Y['ebit']}:H{Y['ebit']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("m0", "模型：基準的等效營業利益率（FY2029–FY2033，以同一係數加權）", f"=(B{A['ev']}-B{A['E0']})/B{A['S']}", "0.0%", "終值年（FY2033）權重大")
    kv("m1", "現價隱含的營業利益率（GAAP，SBC 費用化）", f"=(B{A['evr']}-B{A['E0']})/B{A['S']}", "0.0%")
    kv("m_chk", "判讀", f'=IF(B{A["m1"]}>1,"超過 100%：單靠營業利益率無法支持現價",IF(B{A["m1"]}<0,"低於 0：現價低於任何正營業利益率的價值",IF(B{A["m1"]}>MAX(D{Y["m"]}:H{Y["m"]}),"高於模型預測期任一年","在模型預測期範圍內")))', "@")
    r += 1
    f_(RV, f"A{r}", "(b) 現價隱含的營收規模（FY2029–FY2033 營收與營業利益等比例調整；營業利益率不變，折舊、資本支出、營運資金不變）", bold=True)
    r += 1
    kv("EB", "FY2029–FY2033 營業利益 × 貢獻係數合計（US$M；調整一倍所改變的 EV）", f"=SUMPRODUCT(B{Y['ebit']}:H{Y['ebit']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("s1", "現價隱含的營收倍數（模型＝1）", f"=1+(B{A['evr']}-B{A['ev']})/B{A['EB']}", "0.00")
    kv("rv1", "現價隱含的 FY2029 營收（US$M）", f"=B{A['s1']}*D{Y['rev']}", "#,##0.0")
    kv("rv0", "模型：FY2029 營收（情境 B；US$M）", f"=D{Y['rev']}", "#,##0.0")
    kv("g1", "現價隱含的 FY2029 營收年增率（上列放大全部落在 FY2029 一年的換算；FY2030 起年增同模型）", f"=B{A['rv1']}/C{Y['rev']}-1", "0.0%", "把上列營收放大一次加在 FY2029 時的年增；只是倍數的換算讀法，不是預測，也不代表市場預期 FY2029 一年跳升")
    kv("g0", "模型：FY2029 營收年增率（情境 B）", f"=D{Y['rev']}/C{Y['rev']}-1", "0.0%")
    r += 1
    f_(RV, f"A{r}", "(c) 現價隱含的 WACC（各年現金流不變；永續期 RONIC＝WACC＋超額報酬差；二分法 40 次）", bold=True)
    r += 1
    for j, h in enumerate(["次", "下界", "上界", "中點", "中點的評價日每股價值（美元）"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1
    cfr, tr, nor, ffr = CBB["cf"], CBB["t"], CBB["nopat"], CBB["fcff"]
    tvdf_t = f"(DATE(2027,1,31)-val_date)/365+6"

    def ev_at(w):
        cf = f"CF!$F${cfr}:$L${cfr}"
        tvc = (f"IF(tv_alt=1,CF!$L${ffr}*(1+g_tv)/({w}-g_tv),CF!$L${nor}*(1+g_tv)*(1-g_tv/({w}+ronic_sp))/({w}-g_tv))")
        return f"SUMPRODUCT({cf},1/(1+{w})^CF!$F${tr}:$L${tr})+{tvc}/(1+{w})^({tvdf_t})"
    b0 = r
    for i in range(40):
        f_(RV, f"A{r}", i + 1)
        if i == 0:
            f_(RV, f"B{r}", "=g_tv+0.005")
            f_(RV, f"C{r}", "=0.4")
        else:
            f_(RV, f"B{r}", f"=IF(E{r - 1}>$B${A['v0']},D{r - 1},B{r - 1})")
            f_(RV, f"C{r}", f"=IF(E{r - 1}>$B${A['v0']},C{r - 1},D{r - 1})")
        f_(RV, f"D{r}", f"=(B{r}+C{r})/2")
        f_(RV, f"E{r}", f"=({ev_at(f'D{r}')}+$B${A['oth']})/$B${A['sh']}", "0.00")
        for c in "BCD":
            RV[f"{c}{r}"].number_format = "0.0000%"
        r += 1
    kv("w1", "現價隱含的 WACC", f"=D{r - 1}", "0.00%", "搜尋區間：永續成長率＋0.5 個百分點～40%")
    kv("w0", "模型 WACC", "=wacc", "0.00%")
    kv("w_chk", "核對：以模型 WACC 代入同一公式的 EV − 情境 B EV（應為 0）", f"={ev_at('wacc')}-B{A['ev']}", "0.000000")
    kv("w_res", "核對：隱含 WACC 下的評價日每股價值 − 支持現價所需值（美元；在區間內有解時應接近 0）", f"=E{b0 + 39}-B{A['v0']}", "0.000000")
    kv("w_flag", "判讀", f'=IF(ABS(B{r - 1})<0.5,"區間內有解","無解：即使折現率降到搜尋下界，每股價值仍低於支持現價所需值")', "@")
    r += 1
    f_(RV, f"A{r}", "B. Comparable（同業 P/S）：支持現價所需的倍數", bold=True)
    r += 1
    for j, h in enumerate(["項目", "現價隱含", "模型", "差距（現價隱含 ÷ 模型 − 1）"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1
    cmpb = VR["cmp0"]

    def cmp_(key, label, fi, fm, fmt):
        nonlocal r
        f_(RV, f"A{r}", label)
        f_(RV, f"B{r}", fi, fmt)
        f_(RV, f"C{r}", fm, fmt)
        f_(RV, f"D{r}", f"=B{r}/C{r}-1", "+0.0%;-0.0%")
        A[key] = r
        r += 1
    cmp_("sps", "情境 B 每股價值（目標時點；Comparable 主腿 P/S，美元）", "=px", f"=Val!C{VR['c_cmpps']}", "0.00")
    cmp_("spe", "隱含 P/S（現價 ÷ 目標時點每股 TTM 營收；倍）", f"=px/(Val!$C${VR['c_ttm']}/Val!$C${VR['c_shs']})", "=ps_peer*rel_mult", "0.00")
    cmp_("scmp", "加權（DCF 不變）：支持現價所需的 Comparable 每股價值（情境加權；美元）", f"=(px-w_dcf*Val!$B${VR['tpdcf']})/(1-w_dcf)", f"=Val!$B${VR['tpcomp']}", "0.00")
    r += 1
    f_(RV, f"A{r}", "C. 摘要（HTML 用；公式帶數字）", bold=True)
    r += 1
    f_(RV, f"A{r}", tf("現金流折現法：情境 B 的企業價值 ", (f"B{A['ev']}", "#,##0"), " 百萬美元，每股價值 ", (f"B{A['v_b']}", "0.00"), " 美元（評價日）；現價 ", ("px", "0.00"),
                      " 美元相當於企業價值為模型的 ", (f"B{A['evx']}", "0.00"), " 倍。單靠一個因素達成時，需要：折現率 ", (f"IF(ABS(B{A['w_res']})<0.5,TEXT(B{A['w1']},\"0.0%\"),\"無解（下界 \"&TEXT(B{A['w1']},\"0.0%\")&\" 仍不足）\")", "@"), "（模型 ", (f"B{A['w0']}", "0.0%"),
                      "）；或 FY2029–FY2033 營收與營業利益為模型的 ", (f"B{A['s1']}", "0.00"), " 倍（FY2029 營收 ", (f"B{A['rv1']}", "#,##0"), " 百萬美元，模型 ", (f"B{A['rv0']}", "#,##0"),
                      "）；或預測期營業利益率 ", (f"B{A['m1']}", "0%"), "（模型等效約 ", (f"B{A['m0']}", "0%"), "，終值年權重大）。"))
    A["sum_dcf"] = r
    r += 1
    f_(RV, f"A{r}", tf("同業倍數法：現價 ", ("px", "0.00"), " 美元相當於目標時點每股 TTM 營收的 ", (f"B{A['spe']}", "0.00"), " 倍 P/S，模型採用 ", (f"C{A['spe']}", "0.00"),
                      " 倍；現價的 P/S 比模型採用值", ("IF(B" + str(A['spe']) + "<C" + str(A['spe']) + ",\"低\",\"高\")", "@"), (f"ABS(D{A['spe']})", "0%"), "。"))
    A["sum_cmp"] = r
    RV.column_dimensions["A"].width = 76
    for c in "BCDEFGH":
        RV.column_dimensions[c].width = 14
    A["yh"] = yh
    A["b0"] = b0
    A.update({f"y_{k}": v for k, v in Y.items()})
    return A


def recon(wb, RC, VR, kreq, keyrow):
    PBB, TBB = PB["B"], TB["B"]
    A = {}
    f_(RC, "A1", "Recon — 對帳：公司指引、賣方共識與模型（情境 B）。指引與共識為 Interested-party，只在本頁對照，不進基準（原則第 10 節第 59 條）。口徑：營收＝GAAP 合併營收；非 GAAP 為公司自訂口徑。", bold=True)
    r = 3

    def sec(title, heads):
        nonlocal r
        f_(RC, f"A{r}", title, bold=True)
        r += 1
        for j, h in enumerate(heads, 1):
            f_(RC, f"{L_(j)}{r}", h, bold=True, fill=HDR)
        r += 1

    def row(key, label, vals, fmts, note=""):
        nonlocal r
        f_(RC, f"A{r}", label)
        for j, (v, nf) in enumerate(zip(vals, fmts)):
            if v is not None:
                f_(RC, f"{L_(2 + j)}{r}", v, nf)
        if note:
            f_(RC, f"{L_(2 + len(vals))}{r}", note)
        A[key] = r
        r += 1
    q = Q4
    sec("1. 公司指引對帳（2026-11-24 指引；Interested-party，只作對照）", ["項目", "模型（情境 B）", "指引或共識", "差距（模型相對對照）", "說明"])
    for key, lab, fm, ref, nf, note in [
        ("q4rev", "Q4 FY2027 總營收（US$M）：模型 vs 指引中點", f"=Q4E!B{q['rev']}", "=g_rev_q4", "#,##0.0", "指引 2,220–2,235；模型為 Q4E（三大家族與其他產品年增 Assumed）"),
        ("fy26rev", "FY2027 總營收（US$M）", f"=PL!F{PBB['rev']}", "=g_rev27", "#,##0.0", "指引 8,360–8,375（9M 實績＋Q4E）"),
        ("fy26ngoi", "FY2027 非 GAAP 營業利益率", f"=PL!F{PBB['ngopm']}", "=g_ngm27", "0.0%", "指引 39.2–39.3%"),
        ("fy26fcf", "FY2027 自由現金流（US$M）", f"=CF!F{CB['B']['fcf']}", "=g_fcf27", "#,##0.0", "指引 2,725–2,750；模型 Q4 營運資金率 nwc_q4r 校到指引中點隱含的 Q4 自由現金流"),
        ("fy28rev", "FY2028 總營收（US$M）：模型 vs 賣方共識", f"=PL!G{PBB['rev']}", "=c_rev28", "#,##0.0", "StockAnalysis 預測頁 2026-11-18（Interested-party）"),
        ("run30", "FY2029 非 GAAP 營業利益率：模型 vs 管理層目標 41%", f"=PL!H{PBB['ngopm']}", "=g_ngm29", "0.0%", "管理層目標（Interested-party）；模型以增量利益率 inc_m 推得"),
        ("tpc", "目標價（US$）：模型加權 vs 賣方平均", f"=Val!B{VR['tp']}", "=c_tp", "0.00", "StockAnalysis 36 位（2026-12-05 頁面）；只作對照")]:
        f_(RC, f"A{r}", lab)
        f_(RC, f"B{r}", fm, nf)
        f_(RC, f"C{r}", ref, nf)
        f_(RC, f"D{r}", f"=B{r}/C{r}-1", "+0.0%;-0.0%")
        if key in ("fy26ngoi", "run30"):
            f_(RC, f"E{r}", tf(("IF(D" + str(r) + ">0,\"高於\",\"低於\")", "@"), "對照 ", (f"ABS(B{r}-C{r})*100", "0.00"), " 個百分點（相對差距 ", (f"D{r}*100", "+0.0;-0.0"), "%）；", note))
        else:
            f_(RC, f"E{r}", tf(("IF(D" + str(r) + ">0,\"高於\",\"低於\")", "@"), "對照 ", (f"ABS(D{r})*100", "0.0"), "%；", note))
        A[key] = r
        r += 1
    r += 1
    sec("2. 指引差距歸因與 NTM 期間效果", ["項目", "數值", "說明"])
    row("q4gap", "Q4 總營收：模型 − 指引中點（US$M）", [f"=Q4E!B{q['rev']}-g_rev_q4"], ["+#,##0.0;-#,##0.0"], "落差來自 Q4 三大家族與其他產品年增假設")
    row("q4_implied", "指引中點隱含的 Q4 總營收年增（對 Q4 FY2026 的 1,957）", [f"=g_rev_q4/h_rev_q426-1"], ["0.0%"], "Q3 實績總營收年增 16.6%（含 MaintainX）")
    row("q4_pct", "落差占 Q4 總營收", [f"=B{A['q4gap']}/g_rev_q4"], ["+0.0%;-0.0%"], "")
    row("m27", "模型 FY2028 非 GAAP 營業利益率（情境 B）／FY2027 指引", [f"=PL!G{PBB['ngopm']}", "=g_ngm27"], ["0.0%", "0.0%"], "FY2028 指引未公布（預計 2027-02）；管理層稱 FY2028 利益率『小幅改善』（Interested-party）")
    row("ntm27", "NTM：FY2027 營收墊高（US$M；已含於實績）／FY2028 起逆風（US$M，情境 B）", [f"=Thesis!F{TBB['nt']}", f"=Thesis!G{TBB['nt']}"], ["#,##0.0", "#,##0.0"], "FY2027 約 +1.5 個百分點（管理層）；FY2028 ntm_28（Assumed）；兩者都不影響非 GAAP 營業利益金額")
    r += 1
    sec("3. 反解：支持現價所需的主導變數（整本重算；快照）", ["項目", "數值", "說明"])
    kr = kreq or {}
    row("k_key", "主導變數：增量非 GAAP 營業利益率（增量利益率；基準 47%，Assumed）", [kr.get("base", None)], ["0.0%"], "營收每增 1 美元的營業利益增量；建置時整本重算快照")
    row("k_req", "反解值：使加權目標價＝現價所需的增量利益率", [kr.get("required", None)], ["0.0%"], "割線法，LibreOffice 整本重算；超過 100% 表示單靠此變數無解")
    row("k_m", "反解值對應的 FY2028 非 GAAP 營業利益率", [kr.get("margin27", None)], ["0.0%"], "對照：FY2027 指引 39.2–39.3%；FY2029 目標 41%（Interested-party）")
    row("k_tp", "核對：反解值代入後的加權目標價（US$）", [kr.get("tp", None)], ["0.00"], "應≈現價")
    row("k_dn", "評等翻轉（中立→放空）：加權目標價上檔空間觸及 −25% 所需的增量利益率", [kr.get("flip_m25", None)], ["0.0%"], "整本重算快照")
    row("k_up", "評等翻轉（中立→買進）：上檔空間觸及 +25% 所需的增量利益率", [kr.get("flip_p25", None)], ["0.0%"], "整本重算快照")
    r += 1
    sec("4. 資料日期核對（相對股價基準日；超過 2 個交易日標逾期；工作單 G2.10）", ["項目", "資料日", "與股價基準日相差（交易日）", "狀態"])
    for key, lab, dn in [("d_rf", "無風險利率", "rf_date"), ("d_ps", "同業 P/S（主腿；最舊同業資料日）", "ps_peer_date"), ("d_cons", "賣方共識", "c_date"), ("d_px", "現價", "px_date")]:
        f_(RC, f"A{r}", lab)
        f_(RC, f"B{r}", f"={dn}", "yyyy-mm-dd")
        f_(RC, f"C{r}", f"=NETWORKDAYS(MIN(B{r},px_date),MAX(B{r},px_date))-1", "0")
        f_(RC, f"D{r}", f'=IF(C{r}>2,"逾期","未逾期")')
        A[key] = r
        r += 1
    f_(RC, f"A{r}", "β 兩來源（StockAnalysis 2026-12-05 頁、Yahoo 2026-10-23 存檔頁）日期未對齊（只作承重區間）；賣方目標價頁面 2026-12-05（晚於 Q3 財報 2026-11-24，距現價日超過 2 個交易日，標逾期；只作對照）。")
    r += 2
    sec("5. 同業可比性（工作單 G2.6；倍數分母期間、會計準則、租賃處理）", ["同業", "P/S（倍）", "會計準則／租賃處理", "備註"])
    _pd = f"價格日 {HI.PPD}"
    ps_rows = [("Adobe", "psp_adbe", "美國 GAAP", _pd + "；設計軟體同一次產業"), ("PTC", "psp_ptc", "美國 GAAP；9 月底年度", _pd + "；CAD／PLM"),
               ("Bentley Systems", "psp_bsy", "美國 GAAP", _pd + "；基礎建設工程軟體"), ("Trimble", "psp_trmb", "美國 GAAP；含硬體", _pd + "；營建與測量"),
               ("Figma", "psp_fig", "美國 GAAP", _pd + "；設計協作；上市僅 5 季")]
    A["peer0"] = r
    for n, k, note, note2 in ps_rows:
        f_(RC, f"A{r}", n)
        f_(RC, f"B{r}", f"={k}", "0.00")
        f_(RC, f"C{r}", note)
        f_(RC, f"D{r}", note2 + "；分母為最新 TTM 營收（共用同業現價檔），GAAP 營收口徑")
        r += 1
    A["peer_end"] = r - 1
    row("pe_med", f"同業中位 P/S（{HI.PP_N} 家）", ["=ps_peer"], ["0.00"], "股權倍數：乘 ADSK 目標時點 TTM 營收再除以基本流通股數（股權口徑，無少數股權；淨負債未扣）")
    row("ps_med", f"同業中位 P/S（主腿；B＝現價日中位，C＝資料庫最近一季中位，僅 {HI.PP['db_last_quarter']['n_peers']} 家同業有該季）", ["=ps_peer", "=ps_peer_db"], ["0.00", "0.00"], f"{HI.PP_N} 家同業價格日 {HI.PPD}（逾期 {HI.PP['n_stale']} 家：{HI.PP_STALE}），見第 4 節；C 為 Sens 對照案（資料庫最近一季中位）")
    row("ps_rel", "ADSK 現行 P/S 相對值（現價日）／模型相對倍數係數", ["=rel_ps_now", "=rel_mult"], ["0.00", "0.00"], f"係數取 P/S 讀數 {HI.RM['ps_reading']:.2f} 與前瞻 PSG 讀數 {HI.PSG_FWD:.2f} 的幾何平均；現行相對值 {HI.PP_OWN / HI.PP['peer_median_ps']:.2f} {"高於" if HI.PP_OWN / HI.PP["peer_median_ps"] > HI.RM_FWD else "低於"}係數")
    _pst = HI.RM["ps_stats"]
    row("ps_hist", f"ADSK 對同業 P/S 相對值，近 {_pst['n']} 季（單看 P/S）：中位／最低／最高", [_pst["median"], _pst["min"], _pst["max"]], ["0.00", "0.00", "0.00"],
        f"{HI.RELJ}：ps_stats（Derived）；現價日現行相對值見上一列 B 欄。模型的相對倍數係數 rel_mult 是 P/S 讀數與 PSG 讀數的幾何平均（合成值），不是單一歷史序列的中位")
    row("sh_ps", "股數口徑：ADSK 現價日 P/S 的股數（流通股，百萬股）／DCF 除數（評價股數，百萬股）", ["=sh_basic", "=sh_val"], ["0.000", "0.000"],
        "v0.2 起 P/S 與 Comparable 都用流通股 208；DCF 用含 RSU 與 PSU 的評價股數")
    row("sh_ps_tp", "對照：主腿改除評價股數（v0.1 口徑）時：Comparable 目標價／加權目標價／上檔空間（只作對照，不進目標價）",
        [f"=Val!B{VR['tpcomp']}*sh_basic/sh_val", f"=w_dcf*Val!B{VR['tpdcf']}+(1-w_dcf)*B{r}", f"=C{r}/px-1"], ["0.00", "0.00", "+0.0%;-0.0%"],
        "v0.1 的算法少算約兩個百分點")
    r += 1
    sec("6. AI 淨效果（情境 A／B／C，FY2033E，US$M）", ["項目", "情境 A", "情境 B", "情境 C"])
    for k, lab, key, nf in [("ai_rev", "AI 增量：AI 計價營收", "aiRev", "#,##0.0"), ("ai_loss", "AI 侵蝕：AutoCAD、AEC、MFG 席位減少的營收損失", "loss", "#,##0.0"), ("ai_lacad", "其中 AutoCAD 與 LT", "lacad", "#,##0.0"), ("ai_inc", "增量推論成本", "inc", "#,##0.0"),
                            ("ai_net", "AI 淨效果", "net", "#,##0.0"), ("ai_brk", "損益兩平每任務等效售價（US$）", "brk", "0.00"), ("ai_price", "模型每任務等效售價（US$）", "price", "0.00"),
                            ("ai_npc", "AI 淨效果占無侵蝕核心營收比", "npc", "0.0%"), ("ai_share", "推論成本占非 GAAP 營業成本", "share", "0.0%")]:
        f_(RC, f"A{r}", lab)
        for c, s in zip("BCD", SC):
            f_(RC, f"{c}{r}", f"=Thesis!L{TB[s][key]}", nf)
        A[k] = r
        r += 1
    r += 1
    sec("7. DCF 讀數：股票薪酬費用化（進加權目標價）與加回（只作對照，工作單 G5.3）", ["項目", "費用化（基準）", "加回（對照）", "差額"])
    row("ab_ps", "DCF 每股價值，評價日（US$；情境加權）", [f"=Val!B{VR['ab_ps0']}-Val!B{VR['gap_sbc']}/(1+ke)^t_tgt", f"=Val!B{VR['ab_ps0']}", f"=C{r}-B{r}"], ["0.00", "0.00", "+0.00;-0.00"], "加回＝股票薪酬稅後現值（含終值）；股數不變")
    row("ab_tp", "DCF 目標價（US$；情境加權）", [f"=Val!B{VR['tpdcf']}", f"=Val!B{VR['ab_tp']}", f"=C{r}-B{r}"], ["0.00", "0.00", "+0.00;-0.00"], "加權目標價只用費用化讀數")
    row("ab_up", "相對現價", [f"=Val!B{VR['updcf']}", f"=Val!B{VR['ab_up']}", f"=C{r}-B{r}"], ["+0.0%;-0.0%", "+0.0%;-0.0%", "+0.0%;-0.0%"], "")
    f_(RC, f"A{r}", tf("DCF（股票薪酬加回）每股價值 ", (f"C{A['ab_ps']}", "0.00"), " 美元（評價日），目標價 ", (f"C{A['ab_tp']}", "0.00"), " 美元；費用化讀數為 ", (f"B{A['ab_ps']}", "0.00"), "、", (f"B{A['ab_tp']}", "0.00"), "。只作對照，不進加權目標價。"))
    A["ab_txt"] = r
    r += 2
    sec("8. 未找到清單", ["項目", "狀態", "出處"])
    import facts_autodesk as FH
    A["nf0"] = r
    for t in FH.NOT_FOUND:
        f_(RC, f"A{r}", t)
        f_(RC, f"B{r}", "未找到")
        r += 1
    A["nf1"] = r - 1
    r += 1
    sec("9. 分不出來清單（有數字但現有證據分不出原因或歸屬；與「未找到」分開）", ["項目", "狀態", "說明"])
    A["ind0"] = r
    for t in FH.INDISTINGUISHABLE:
        f_(RC, f"A{r}", t)
        f_(RC, f"B{r}", "分不出來")
        r += 1
    A["ind1"] = r - 1
    RC.column_dimensions["A"].width = 80
    RC.column_dimensions["E"].width = 60
    return A


def readme(wb, RD, build_id, VR, RVA, RCA, vw, SENS):
    TBB, PBB = TB["B"], PB["B"]
    f_(RD, "A1", tf(f"Autodesk（ADSK）個股模型 {VERSION}｜build_id {build_id}｜資料截止日 ", ("data_date", "yyyy-mm-dd"), f"｜成品日 {BUILD_DATE}｜股價基準日 ", ("px_date", "yyyy-mm-dd"), "｜評價日 ", ("val_date", "yyyy-mm-dd"), "｜Tokenomics 快照 v22.5｜本版未做先驗"))
    f_(RD, "A2", tf(f"{VERSION} 要點（同業法口徑修正，營運假設不變）：（0）相對倍數的本公司成長率改用模型 FY2028 年增 ", ("g_ntm_co", "0.0%"), "（v0.1 用賣方 ", ("g_ntm_cons", "0.0%"), "）；同業法改除基本流通股 ", ("sh_basic", "0"), " 百萬股。（1）市場輸入讀資料檔：現價 ", ("px", "0.00"), "（", ("px_date", "yyyy-mm-dd"), "）、rf ", ("rf", "0.00%"), "（美國財政部 2026-12-18）、同業中位 P/S ", ("ps_peer", "0.00"), f"（{HI.PPD}，{HI.PP_N} 家，逾期 {HI.PP['n_stale']} 家）、相對倍數係數 ", ("rel_mult", "0.00"), "（P/S 讀數 ", ("rm_ps", "0.00"), "、前瞻 PSG 讀數 ", ("rm_psg", "0.00"), "）。（2）財報實績：最近實績季為 Q3 FY2027（2026-10-31；8-K 新聞稿 2026-11-24）。（3）淨負債：現金與有價證券 US$M ", ("cash_0", "#,##0"), "、策略性投資 ", ("strat_inv", "#,##0"), "、債務本金 ", ("debt_0", "#,##0"), "。（4）加權目標價 US$", (f"Val!B{VR['tp']}", "0.00"), "（DCF ", (f"Val!B{VR['tpdcf']}", "0.00"), "、Comparable ", (f"Val!B{VR['tpcomp']}", "0.00"), "），上檔空間 ", (f"Val!B{VR['up']}", "+0.0%;-0.0%"), "，評等 ", (f"Val!B{VR['rec']}", "@"), "。"))
    f_(RD, "A3", tf("命題：Autodesk 與 Adobe 同屬設計軟體，但 DWG、RVT 與 Fusion 資料模型承載工程資料與協作紀錄，護城河在檔案格式與工程資料；AI 一方面可自動化 2D 製圖、減少 AutoCAD 席位，一方面讓 AEC 與 MFG 平台可以就工程資料與代理自動化收費。情境 B 下 FY2033 AI 淨效果 US$M ", (f"Thesis!L{TBB['net']}", "#,##0"),
                    "（AI 計價營收 ", (f"Thesis!L{TBB['aiRev']}", "#,##0"), " − 席位侵蝕 ", (f"Thesis!L{TBB['loss']}", "#,##0"), (f'IF(Thesis!L{TBB["inc"]}<0," ＋ 推論成本低於 FY2027 基期的節省 "&TEXT(-Thesis!L{TBB["inc"]},"#,##0")," − 增量推論成本 "&TEXT(Thesis!L{TBB["inc"]},"#,##0"))', "@"), "）。"))
    f_(RD, "A4", tf("核心問題：按席位的 AutoCAD 被侵蝕多少，對比 AEC 與 MFG 雲端與資料平台的成長：FY2033 情境 B AutoCAD 與 LT（含侵蝕）US$M ", (f"Thesis!L{TBB['acad']}", "#,##0"), "、AEC ", (f"Thesis!L{TBB['aec']}", "#,##0"), "、MFG ", (f"Thesis!L{TBB['mfg']}", "#,##0"),
                    "；FY2026 實績分別為 ", ("h_acad_26", "#,##0"), "、", ("h_aec_26", "#,##0"), "、", ("h_mfg_26", "#,##0"), "。AI 淨效果情境 A／B／C 為 US$M ", (f"Thesis!L{TB['A']['net']}", "#,##0"), "／", (f"Thesis!L{TB['B']['net']}", "#,##0"), "／", (f"Thesis!L{TB['C']['net']}", "#,##0"), "。"))
    f_(RD, "A5", tf("投資建議：", (f"Val!B{VR['rec']}", "@"), "——在『三大產品家族依年增收斂路徑、AutoCAD 席位侵蝕與 AI 計價採用率依情境、NTM 於 FY2028 轉為逆風、非 GAAP 利益率依增量利益率延伸、股票薪酬費用化（不加回）』的基準假設下；加權目標價 US$",
                    (f"Val!B{VR['tp']}", "0.00"), "（DCF ", (f"Val!B{VR['tpdcf']}", "0.00"), "、Comparable ", (f"Val!B{VR['tpcomp']}", "0.00"), "），上檔空間 ", (f"Val!B{VR['up']}", "+0.0%;-0.0%"),
                    "（現價 US$", ("px", "0.00"), "，", ("px_date", "yyyy-mm-dd"), "）。"))
    f_(RD, "A6", tf("重點觀察 1：DCF 與 Comparable 差 US$", (f"ABS(Val!B{VR['gap']})", "0.00"), "；股票薪酬費用化占 US$", (f"Val!B{VR['gap_sbc']}", "0.00"), "，其餘為同業倍數與成長差。ADSK 現價日 P/S 為同業中位數的 ",
                    (f"Val!B{VR['perel']}", "0.00"), " 倍（相對倍數係數 ", ("rel_mult", "0.00"), "，P/S 與前瞻 PSG 兩讀數的幾何平均，Derived）。"))
    f_(RD, "A7", tf("重點觀察 2：距評等界線 ", (f"Val!B{VR['bdist']}", "0.0"), " 個百分點（最近界線 ", (f"Val!C{VR['bdist']}", None), "）；", (f"Val!E{VR['bdist']}", "@"), "。"))
    f_(RD, "A8", tf("重點觀察 3：收支關卡（FY2027–FY2031 自由現金流減股利，情境 B）US$M ", (f"Val!B{VR['gatev']}", "#,##0"), "，", (f"IF(Val!B{VR['gatev']}<0,\"未通過\",\"通過\")", "@"),
                    "；DCF 終值占 EV（情境 B）", (f"Val!C{VR['tvsh2']}", "0%"), "；現價要成立，所需企業價值為情境 B 的 ", (f"RevDCF!B{RVA['evx']}", "0.00"), " 倍（RevDCF!B", str(RVA['evx']), "），換成 FY2029 起營收與營業利益等比例放大則為 ", (f"RevDCF!B{RVA['s1']}", "0.00"), " 倍（RevDCF!B", str(RVA['s1']), "）。"))
    f_(RD, "A9", tf("指引對照（Interested-party）：Q4 FY2027 總營收模型 US$M ", (f"Recon!B{RCA['q4rev']}", "#,##0"), " 對指引中點 ", (f"Recon!C{RCA['q4rev']}", "#,##0"), "（", (f"Recon!D{RCA['q4rev']}", "+0.0%;-0.0%"), "）；"
                    "FY2027 非 GAAP 營業利益率模型 ", (f"Recon!B{RCA['fy26ngoi']}", "0.0%"), " 對指引 ", (f"Recon!C{RCA['fy26ngoi']}", "0.0%"), "（指引只在 Recon 對照，不進基準）。"))
    f_(RD, "A10", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", bold=True)
    for j, h in enumerate(["頁", "輸入（In 頁鍵）", "推導量", "因果方向"], 1):
        f_(RD, f"{L_(j)}11", h, bold=True)
    mp = [("Thesis", "q4_yoy、q4_ps_yoy、g_acad_28／33、g_aec_28／33、g_mfg_28／33、g_oth_28／33", "三大家族與其他產品（無侵蝕路徑）", "年增上升 → 營收上升"),
          ("Thesis", "acad_exp、repl_A／B／C、plat_fac", "AutoCAD 與平台席位的 AI 侵蝕", "減少率與可取代占比上升 → 營收下降"),
          ("Thesis", "ntm_27、ntm_28", "NTM 期間效果（營收水準；不影響非 GAAP 營業利益）", "逆風加大 → 營收下降、利益不變"),
          ("Thesis", "ai_rev_27、ai_px、ad_A／B／C、price_0；tok_*、ctx_m、succ、mix_*、tkp_*、route、tk_pscale、link_pass、pd_tok、emb_pct、emb_g", "AI 計價營收、增量推論成本", "採用率上升 → 增量營收上升；token 價格上升 → 推論成本上升"),
          ("PL", "ng_cogs、q4_ngm、inc_m、sbc_pct、sbc_inc、am_*、oadj_pct、restr_q4、tx_q4adj、cogs_adj_sh", "毛利、營業利益、EPS（GAAP 與非 GAAP）", "增量利益率上升 → 營業利益上升"),
          ("CF", "dep_pct、cx_pct、nwc_k、nwc_q4r、ntm_b_q426、tax、int_y、kd_pre、bb_pct", "FCFF、收支關卡、現金", "資本支出上升 → FCFF 下降"),
          ("Val", "rf、beta、erp、g_tv、ronic_sp、psp_*、rel_mult（rm_ps、rm_psg、g_ntm_*）、w_dcf、cash_0、strat_inv、debt_0、股數（sh_basic、rsu_dil、forfeit）", "DCF、Comparable、加權目標價、投資建議", "WACC 上升 → DCF 下降；同業 P/S 與係數上升 → Comparable 上升")]
    for i, rw in enumerate(mp):
        for j, v in enumerate(rw):
            f_(RD, f"{L_(j + 1)}{12 + i}", v)
    f_(RD, "A20", "版本要點", bold=True)
    f_(RD, "A21", "版本沿革：v0.2（2026-12-24）：同業法口徑修正（本公司成長率改用模型 FY2028 年增、係數夾在歷史範圍、每股改除基本流通股）；營運假設不變。v0.1（2026-12-21）：新建。數值皆為本版輸入的函數。")
    f_(RD, "A22", "官方分部：單一營運與應報導分部（10-K FY2026）；營收以產品家族揭露（Q3 FY2027 起新口徑：AEC、AutoCAD 與 AutoCAD LT、MFG、其他產品）；對帳核對列為 0（PL 頁各情境區塊、Hist 頁）。")
    f_(RD, "A23", "推論成本讀 Tokenomics v22.5 快照（data/tokenomics_snapshot_v22.5.json）；不自行估 token 價格；價格年降標「待 AI供應鏈 登錄」。")
    f_(RD, "A24", "研究包：data/research_autodesk.md、facts_autodesk.csv、segments.json。")
    f_(RD, "A25", "模型狀態（README、Sens、HTML 三處 build_id 相同；Sens 頁比對輸入指紋）", bold=True)
    f_(RD, "A26", f'="build_id "&Sens!D{SENS["bid"]}&"；模型狀態 "&Sens!D{SENS["status"]}&"（Sens 與 Recon 反解為建置快照：只在 Excel 改 In 頁而未重跑 make_v01.sh 時顯示 STALE）"')
    f_(RD, "A28", "市場資料日期、失效條件與可證偽指標", bold=True)
    f_(RD, "A29", tf("市場資料日期：現價 ", ("px_date", "yyyy-mm-dd"), "（Yahoo Finance 日線收盤）；rf ", ("rf_date", "yyyy-mm-dd"), "（美國財政部）；同業 P/S 價格日 ", ("ps_peer_date", "yyyy-mm-dd"), "；賣方目標價 ", ("c_date", "yyyy-mm-dd"), "（只作對照）；公司指引 2026-11-24（Q3 FY2027）；逾期核對見 Recon 第 4 節。"))
    f_(RD, "A30", tf("合理性關卡診斷與終值自洽：", (f"Val!B{VR['san_diag']}", "@"), "；", (f"Val!B{VR['tc_flag']}", "@"), "。下一個事件：Q4 FY2027 財報預計 2027 年 2 月下旬（含 FY2028 指引與 NTM 逆風幅度）。"))
    f_(RD, "A31", tf("承重 Assumed 1（AutoCAD 可取代席位占比與減少率：acad_exp 40%／60%／80%、repl_A／B／C 1%／3%／6%）。可證偽指標：AutoCAD 與 LT 營收年增（Q3 11%、固定匯率 9%）、NR3；模型 FY2028 AutoCAD 年增（情境 B）", (f"Thesis!G{TBB['acad']}/Thesis!F{TBB['acad']}-1", "0.0%"), "。"))
    f_(RD, "A32", tf("承重 Assumed 2（增量非 GAAP 營業利益率 inc_m 47%，低案＝近四季利益率持平、高案 55%；反解值見 Recon 第 3 節）。可證偽指標：FY2028 指引、FY2029 41% 目標；模型 FY2028 ", (f"PL!G{PBB['ngopm']}", "0.0%"), "、FY2029 ", (f"PL!H{PBB['ngopm']}", "0.0%"), "，FY2033 ", (f"PL!L{PBB['ngopm']}", "0.0%"), "。"))
    f_(RD, "A33", tf("承重 Assumed 3（AEC 年增 g_aec_28 10%／12%／15%、g_aec_33 5%／7%／9%）。可證偽指標：AEC 營收年增（Q3 19%，含 NTM）；模型 FY2028（情境 B）", (f"Thesis!G{TBB['aec']}/Thesis!F{TBB['aec']}-1", "0.0%"), "。"))
    f_(RD, "A34", "失效條件（可觀察）：AutoCAD 與 LT 固定匯率年增降到 3% 以下（席位侵蝕加速）；AEC 年增（扣 NTM）降到 10% 以下；NR3 跌出 100–110% 區間；FY2028 指引非 GAAP 營業利益率不升反降；AI 計價（點數、代理）在 FY2029 前仍未開始收費。")
    f_(RD, "A36", "風險登錄", bold=True)
    for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"], 1):
        f_(RD, f"{L_(j)}37", h, bold=True)
    risks = [("AI 自動化 2D 製圖，AutoCAD／LT 席位減少", "是（acad_exp、repl_A／B／C；情境 C）", "以減少率乘可取代占比的年侵蝕呈現；席位數未揭露", "AutoCAD 與 LT 固定匯率年增、NR3"),
             ("AI 生成設計使 AEC／MFG 使用者減少", "是（plat_fac；Sens 有 plat_fac＝1 案）", "平台席位承載工程資料，侵蝕係數設為 AutoCAD 的 25%", "AEC、MFG 年增"),
             ("NTM 在 FY2028 轉為逆風", "是（ntm_28）", "管理層只說方向，幅度未揭露", "FY2028 指引"),
             ("AI 推論成本", "是（emb_pct、emb_g、任務成本）", "內嵌 AI 成本占比未揭露", "非 GAAP 毛利率"),
             ("營建與製造景氣", "否（以年增區間涵蓋）", "AEC 與 MFG 需求受營建與製造資本支出影響", "AEC、MFG 年增、開票"),
             ("併購整合（MaintainX 36 億美元）", "部分（g_oth_*、am_*）", "營運維護為新市場，商譽 31 億美元", "其他產品年增")]
    for i, rw in enumerate(risks):
        for j, v in enumerate(rw):
            f_(RD, f"{L_(j + 1)}{38 + i}", v)
    f_(RD, "A44", "命題回覆", bold=True)
    f_(RD, "A45", tf("1. AI 為 Autodesk 帶來增量還是侵蝕：FY2033 情境 A／B／C 的 AI 淨效果 US$M ", (f"Thesis!L{TB['A']['net']}", "#,##0"), "／", (f"Thesis!L{TB['B']['net']}", "#,##0"), "／", (f"Thesis!L{TB['C']['net']}", "#,##0"),
                    "（AI 計價營收減席位侵蝕與增量推論成本）；AI 計價營收在情境 B 占 FY2033 營收 ", (f"Thesis!L{TB['B']['aiRev']}/Thesis!L{TB['B']['rev']}", "0.0%"), "。"))
    f_(RD, "A46", tf("2. AutoCAD 侵蝕對比平台成長：FY2026→FY2033 情境 B 年複合成長 AutoCAD 與 LT ", (f"(Thesis!L{TBB['acad']}/h_acad_26)^(1/7)-1", "0.0%"), "、AEC ", (f"(Thesis!L{TBB['aec']}/h_aec_26)^(1/7)-1", "0.0%"), "、MFG ", (f"(Thesis!L{TBB['mfg']}/h_mfg_26)^(1/7)-1", "0.0%"), "；AutoCAD 占營收由 ", ("h_acad_26/h_rev_26", "0%"), " 變為 ", (f"Thesis!L{TBB['acad']}/Thesis!L{TBB['rev']}", "0%"), "。"))
    f_(RD, "A47", tf("3. 現價隱含什麼：所需企業價值為情境 B 的 ", (f"RevDCF!B{RVA['evx']}", "0.00"), " 倍；換成 FY2029 起營收與營業利益等比例放大，須為情境 B 的 ", (f"RevDCF!B{RVA['s1']}", "0.00"), " 倍（與 FY2029 起營業利益無關的企業價值 US$M ", (f"RevDCF!B{RVA['E0']}", "#,##0"), " 不跟著放大，所以營收倍數略高於企業價值倍數）；或目標時點每股 TTM 營收的 P/S 為 ", (f"RevDCF!B{RVA['spe']}", "0.00"), " 倍（模型採用 ", (f"RevDCF!C{RVA['spe']}", "0.00"), "）。"))
    f_(RD, "A49", "未做先驗：本版未套用任何先驗；公開 repo，內容只含公司與市場事實。")
    f_(RD, "A50", "不適用：算力 MW、Tokenomics 自用 AI 讀法 2、Wattonomics（Autodesk 不自建算力，雲端託管向第三方購買）。")
    f_(RD, "A51", "不適用：三層協調（Coord 頁、C0、兩讀數）：非 Siliconomics 覆蓋。")
    f_(RD, "A52", "未做：現金稅率橋；事件型尾端 Sens；席位數與 AI 營收（未揭露）；FY2024–FY2025 產品家族新口徑（以重分類比例換算，Derived）。")
    f_(RD, "A53", "後續待辦：Q4 FY2027 財報與 FY2028 指引滾入（NTM 逆風幅度校準 ntm_28）；AI 計價若開始揭露則校準 ad_*、ai_px；10-K FY2027 的無形資產攤銷表更新 am_*。")
    f_(RD, "A54", "工作單 G2 十條落實：見 README.md。")
    f_(RD, "A55", "本次產業的單位經濟原型：按席位（AutoCAD／LT）＋平台與工程資料（AEC、MFG）＋AI 計價；單位＝可取代製圖席位、平台席位與 AI 任務；詳見 README.md。")
    f_(RD, "A56", tf("AutoCAD 席位侵蝕、平台成長、AI 計價並存；加權目標價 US$", (f"Val!B{VR['tp']}", "0.00"), "，現價 US$", ("px", "0.00"), "，評等", (f"Val!B{VR['rec']}", "@"), "。"))
    f_(RD, "A57", tf("相對倍數與口徑（G5.1、G6）：係數 ", ("rel_mult", "0.00"), "（P/S 單讀數 ", ("rm_ps", "0.00"), "、前瞻 PSG 讀數 ", ("rm_psg", "0.00"), "＝PSG 歷史中位 ", ("rm_psg_med", "0.000"), " × 前瞻成長比 ", ("g_ntm_co/g_ntm_peer", "0.000"), f"（未來一年：ADSK 模型情境 B ", ("g_ntm_co", "0.0%"), "、同業賣方共識中位 ", ("g_ntm_peer", "0.0%"), f"；工具原方法 TTM 成長比 {HI.GR['value']:.2f}，含 NTM 墊高，只作 Sens）。Comparable 主腿：同業中位 P/S ", ("ps_peer", "0.00"), f"（{HI.PP_N} 家）× 係數 × 目標時點 TTM 營收 ÷ 基本流通股數。ADSK 現價日 P/S 相對值 ", (f"Val!B{VR['perel']}", "0.00"), "。"))
    f_(RD, "A58", tf("股票薪酬加回對照（G5.3）：DCF（加回）每股價值 US$", (f"Val!B{VR['ab_ps0']}", "0.00"), "（評價日）、目標價 US$", (f"Val!B{VR['ab_tp']}", "0.00"), "，相對現價 ", (f"Val!B{VR['ab_up']}", "+0.0%;-0.0%"), "；只作對照，不進加權目標價。"))
    RD.column_dimensions["A"].width = 120


def sens_sheet(wb, S, sens, build_id, inhash):
    f_(S, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算後的加權目標價（Val 頁）與 DCF、Comparable 單法目標價；由 敏感度程式 產生。")
    f_(S, "A2", "相對基準＝案例目標價 ÷ 基準加權目標價 − 1。token 價格高案只動成本一邊（上界）；另列價格與成本聯動案與路由案（工作單 G2.2）。情境專屬列（AI 製圖席位減少率、AI 計價採用率）以 A／B／C 三情境並列為其區間，另列三情境同動的加倍／歸零案。")
    for j, h in enumerate(["驅動", "設定", "方向", "加權目標價", "相對基準", "鍵", "說明", "DCF 單法目標價", "Comparable 單法目標價"], 1):
        f_(S, f"{L_(j)}3", h, bold=True, fill=HDR)
    cases = (sens or {}).get("cases", [])
    base_tp = (sens or {}).get("base", {})
    rr = 4
    case_row = {}
    for cs in cases:
        f_(S, f"A{rr}", cs["label"])
        f_(S, f"B{rr}", cs["setting"])
        f_(S, f"C{rr}", cs["side"])
        f_(S, f"D{rr}", cs["tp"], "0.00")
        f_(S, f"E{rr}", f"=D{rr}/Val!$B$8-1", "+0.0%;-0.0%")
        f_(S, f"F{rr}", cs["key"])
        f_(S, f"G{rr}", "重算值（整本重算）")
        f_(S, f"H{rr}", cs["dcf"], "0.00")
        f_(S, f"I{rr}", cs["cmp"], "0.00")
        case_row[(cs["key"], cs["side"])] = rr
        rr += 1
    rr += 1
    f_(S, f"A{rr}", "build_id")
    f_(S, f"D{rr}", build_id)
    bid = rr
    rr += 1
    f_(S, f"A{rr}", "模型狀態")
    f_(S, f"D{rr}", "CURRENT" if sens else "未跑敏感度")
    st = rr
    rr += 1
    f_(S, f"A{rr}", "註：In 頁輸入指紋（敏感度重算時的基準輸入雜湊）")
    f_(S, f"D{rr}", inhash)
    rr += 1
    f_(S, f"A{rr}", "註：基準加權目標價（敏感度重算時）／本檔 Val 頁")
    f_(S, f"D{rr}", base_tp.get("tp"), "0.00")
    f_(S, f"E{rr}", "=Val!B8", "0.00")
    f_(S, f"F{rr}", f'=IF(ABS(D{rr}-E{rr})<0.005,"一致","STALE")')
    rr += 2
    f_(S, f"A{rr}", "加權目標價相對基準（HTML 龍捲風圖用；白話標籤）", bold=True)
    t0 = rr
    rr += 1
    for j, h in enumerate(["輸入（白話）", "輸入取低值", "輸入取高值"], 1):
        f_(S, f"{L_(j)}{rr}", h, bold=True, fill=HDR)
    rr += 1
    keys_seen = []
    for cs in cases:
        if cs["key"] not in keys_seen:
            keys_seen.append(cs["key"])
    for k in keys_seen:
        lab = next(c["label"] for c in cases if c["key"] == k).split("：")[0]
        if k.startswith("tk_pscale+"):
            lab = "token 價格與任務售價聯動（0.5／2 倍）"
        f_(S, f"A{rr}", lab)
        if (k, "低") in case_row:
            f_(S, f"B{rr}", f"=E{case_row[(k, '低')]}", "+0.0%;-0.0%")
        if (k, "高") in case_row:
            f_(S, f"C{rr}", f"=E{case_row[(k, '高')]}", "+0.0%;-0.0%")
        rr += 1
    S.column_dimensions["A"].width = 60
    return {"bid": bid, "status": st, "t0": t0, "first": 4, "last": 3 + len(cases)}


def sources(SR):
    f_(SR, "A1", "Sources — 來源（編號、文件、日期、網址、標記、用途）；逐列出處見 data/facts_autodesk.csv", bold=True)
    for j, h in enumerate(["編號", "文件", "日期", "網址", "標記", "用途"], 1):
        f_(SR, f"{L_(j)}3", h, bold=True, fill=HDR)
    import facts_autodesk as FH
    use = {"K26": "FY2024–FY2026 財報、產品家族、通路、股權", "Q3Q": "10-Q：股數、債務、併購、無形資產、策略性投資、回購", "Q3PR": "Q3 FY2027 財報、新口徑產品家族、指引、資產負債表",
           "Q2PR": "Q2 FY2027 財報", "Q1PR": "Q1 FY2027 財報", "Q4PR": "Q4／FY2026 財報、FY2029 目標", "XBRL": "各期損益與現金流", "CALL": "NTM 期間效果、SBC、AI 說法",
           "SAS": "β、賣方目標價（對照）", "SAF": "賣方營收共識（PSG 成長比與對照）", "YHS": "β", "UST": "無風險利率",
           "RELJ": "相對倍數係數", "PSJ": "同業 P/S", "TKS": "每任務 token、token 市場價、成功率（Analogy）"}
    for i, (k, (url, doc)) in enumerate(FH.SRC.items()):
        tag = "Verified" if k in ("K26", "Q3Q", "Q3PR", "Q2PR", "Q1PR", "Q4PR", "XBRL", "UST") else "Derived" if k in ("RELJ", "PSJ", "TKS") else "Interested-party" if k in ("SAS", "SAF", "CALL") else "Verified"
        for j, v in enumerate([f"S{i + 1:02d}", doc, "", url, tag, use.get(k, "")]):
            f_(SR, f"{L_(j + 1)}{4 + i}", v)
    n = 4 + len(FH.SRC)
    for j_, v_ in enumerate([f"S{len(FH.SRC) + 1:02d}", f"現價：{HI.CLOSES}（ADSK）", HI.PXC["date"], "Yahoo Finance 日線收盤（未還原股利）", "Verified", "現價（In 頁 px）"]):
        f_(SR, f"{L_(j_ + 1)}{n}", v_)
    SR.column_dimensions["B"].width = 60
    SR.column_dimensions["D"].width = 90


def main():
    argv = sys.argv[1:]
    out = argv[0]
    sens = json.load(open(argv[argv.index("--sens") + 1], encoding="utf-8")) if "--sens" in argv and os.path.exists(argv[argv.index("--sens") + 1]) else None
    kreq = json.load(open(argv[argv.index("--kreq") + 1], encoding="utf-8")) if "--kreq" in argv and os.path.exists(argv[argv.index("--kreq") + 1]) else None
    bid = build(out, ov=parse_ov(argv), sens=sens, kreq=kreq)
    print(bid)


if __name__ == "__main__":
    main()
