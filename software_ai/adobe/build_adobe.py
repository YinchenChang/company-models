#!/usr/bin/env python3
"""Adobe（ADBE）個股模型 v0.4 建置腳本（AI 軟體應用 Project；原型 S：按席位計價，生成式工具取代創意席位＝侵蝕；Firefly 與 AI 加值方案按請求計價＝增量）。

用法（由 make_v03.sh 呼叫；敏感度與反解由 sens_adobe.py 呼叫本檔）：
  python3 build_adobe.py <輸出 raw.xlsx> [--sens data/sens_v04_20261224.json] [--kreq data/kreq_v04.json] [--set 鍵=值 ...]
公開 repo：只含公司與市場事實，不含任何個人情境。本版未做先驗。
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

import ad_inputs as HI
from ad_inputs import D, HCOLS, HIST, HLAB, HSUF, INP, SCN_ROWS, SEC

HERE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(HERE, "data")
VERSION = "v0.4"
BUILD_DATE = "2026-12-24"
FILE_DATE = "20261224"
YEARS = list(range(2023, 2033))
YC = {y: L_(3 + i) for i, y in enumerate(YEARS)}          # C..L；FY2026E＝F
FC = list(range(2027, 2033))
SC = ["A", "B", "C"]
SCN_NAME = {"A": "情境 A（席位取代慢、AI-first 放量）", "B": "情境 B（基準）", "C": "情境 C（席位取代快、AI-first 慢）"}
BLUE, BOLD = Font(color="0000FF"), Font(bold=True)
HDR = PatternFill("solid", fgColor="DDEBF7")
PEERJ = json.load(open(os.path.join(HERE, "..", "data", "relmult_hist", "out", "peer_ps_20261127_adobe.json"), encoding="utf-8"))

# ───────── 列號對照（模組層級；gen_html_json.py 匯入）─────────
P_OFF = {"title": 0, "yr": 1, "cmp": 2, "bpc": 3, "osub": 4, "sub": 5, "prod": 6, "svc": 7, "rev": 8, "g": 9, "chk": 10, "chk2": 11, "cogs": 12, "gp": 13, "gm": 14, "opx": 15,
         "ebit": 16, "ebitm": 17, "oth": 18, "pt": 19, "tax": 20, "ni": 21, "nim": 22, "eps": 23, "nig": 24, "sh": 25, "she": 26, "ngcogs": 27, "ngopx": 28,
         "ngop": 29, "ngopm": 30, "sbc": 31, "adj": 32, "restr": 33, "ngeps": 34, "inf": 35}
C_OFF = {"title": 0, "yr": 1, "rev": 2, "gr": 3, "ebit": 4, "tax": 5, "nopat": 6, "da": 7, "cx": 8, "wc": 9, "sbcab": 10, "fcff": 11, "int": 12, "fcf": 13, "bb": 14,
         "cash": 15, "t": 16, "cf": 17, "df": 18, "pv": 19, "spv": 20, "n33": 21, "tv": 22, "tvdf": 23, "tvpv": 24, "ev": 25, "nc": 26, "eq": 27, "shv": 28, "ps0": 29,
         "ps1": 30, "tvsh": 31, "gate": 32, "mincash": 33, "sbcpv": 34, "ps1f": 35}
T_KEYS = ["title", "yr", "n", "sgc", "ec", "S0c", "Sc", "Pc", "pfc", "corec", "sgb", "eb", "S0b", "Sb", "Pb", "coreb", "arr", "gai", "aiRev", "price", "req",
          "cmp", "bpc", "osub", "sub", "prod", "svc", "rev", "gr", "loss", "cpt", "pcost", "emb", "inc", "net", "brk", "share", "chk", "wk"]
T_OFF = {k: i for i, k in enumerate(T_KEYS)}
TBLK = 40
PB = {s: {k: 5 + i * 37 + v for k, v in P_OFF.items()} for i, s in enumerate(SC)}
CB = {s: {k: 5 + i * 37 + v for k, v in C_OFF.items()} for i, s in enumerate(SC)}
TB = {s: {k: 14 + i * TBLK + v for k, v in T_OFF.items()} for i, s in enumerate(SC)}
# 標準損益表（情境 B；HTML 用）放在 PL 頁最後
SIS0 = 5 + 3 * 37 + 1
SIS = {k: SIS0 + i for i, k in enumerate(["title", "yr", "rev", "g", "cogs", "gp", "gm", "opx", "ebit", "ebitm", "oth", "pt", "tax", "ni", "nim", "eps", "nig", "ngeps", "ngop", "ngopm"])}

# Q4E 頁列號
Q4 = {k: 5 + i for i, k in enumerate(["cmp", "bpc", "osub", "sub", "prod", "svc", "rev", "ngcogs", "ngopx", "ngop", "sbc", "adj", "restr", "cogs", "ebit", "oth", "pt", "tax", "ni", "da", "cx", "nwc",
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
        elif p[1] == "@":
            # 文字格直接串接：LibreOffice 的 TEXT(…,"@") 會把「−25%」這類字串當數字轉成 -0.25
            out.append(p[0])
        else:
            out.append(f'TEXT({p[0]},"{p[1]}")')
    return "=" + "&".join(out)


def tier_f(cell):
    return f'IF({cell}>0.5,"強力買進",IF({cell}>0.25,"買進",IF({cell}>=-0.25,"中立",IF({cell}>=-0.5,"放空","強力放空"))))'


def parse_ov(argv):
    ov = {}
    for i, a in enumerate(argv):
        if a == "--set":
            k, v = argv[i + 1].split("=", 1)
            ov[k] = dt.datetime.fromisoformat(v) if len(v) == 10 and v[4] == "-" else float(v)   # 日期值（YYYY-MM-DD）供影響拆解逐步換輸入用
    return ov


EXTRA_CASES = [   # (標籤, 設定文字, 方向, [(鍵, 值)...], 鍵欄文字)
    ("token 價格與請求售價聯動（價格 2 倍）", "tk_pscale＝2；link_pass＝1（成本與售價同步）", "高", [("tk_pscale", 2.0), ("link_pass", 1.0)], "tk_pscale+link_pass"),
    ("token 價格與請求售價聯動（價格 0.5 倍）", "tk_pscale＝0.5；link_pass＝1（成本與售價同步）", "低", [("tk_pscale", 0.5), ("link_pass", 1.0)], "tk_pscale+link_pass"),
    ("同業 P/S＝資料庫最近一季中位（工作單 G7 對照案）", f"ps_peer＝{HI.PP['db_last_quarter']['median']:.3f}（僅 {HI.PP['db_last_quarter']['n_peers']} 家同業；基準 {HI.PP['peer_median_ps']:.2f}）", "高", [("ps_peer", HI.PP["db_last_quarter"]["median"])], "ps_peer+db"),
    ("相對倍數取 P/S 單讀數：relmult_hist 的 ps_only（工作單 G5.1；方法 v2）", f"rel_mult＝ps_only {HI.RMJ['ps_reading']:.3f}（基準＝P/S 讀數與前瞻 PSG 讀數的幾何平均，夾在歷史範圍）", "高", [("rel_mult", HI.RMJ["ps_reading"])], "rel_mult+ps_only"),
    ("相對倍數取 PSG 單讀數：relmult_hist 的 psg_only（工作單 G5.1；方法 v2）", f"rel_mult＝psg_only {HI.RMJ['psg_reading']:.3f}（工具的 TTM 成長比讀數；基準改用前瞻成長）", "高", [("rel_mult", HI.RMJ["psg_reading"])], "rel_mult+psg_only"),
    ("β 兩來源同時 −0.45（採用 β −0.30；工作單 G12.2，DCF 規格第 4 節）", "beta_y＝0.96；beta_fx＝0.92（基準 1.41／1.37）", "低", [("beta_y", 0.96), ("beta_fx", 0.92)], "beta_y+beta_fx"),
    ("β 兩來源同時 +0.45（採用 β +0.30；工作單 G12.2，DCF 規格第 4 節）", "beta_y＝1.86；beta_fx＝1.82（基準 1.41／1.37）", "高", [("beta_y", 1.86), ("beta_fx", 1.82)], "beta_y+beta_fx"),
]
SIDE_NOTE = {"rel_mult": "（低＝ADBE 前瞻成長 2.5%、不夾；高＝兩邊都用過去 12 個月成長）", "tk_pscale": "（上界：只動成本一邊，售價不連動；聯動案另列）", "route": "（路由到便宜模型：全部走 Luna）", "link_pass": "（價格傳導到售價）"}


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
            fm = (lambda x: "公式" if isinstance(x, str) else f"{x:.1%}" if unit == "%" else f"{x:g}")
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
    f_(In, "A2", "事實總帳：data/facts_adobe.csv（逐列出處）與 data/research_adobe.md；Tokenomics v22.0 快照 data/tokenomics_snapshot_v22.0.json。本版未做先驗。")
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
    for j, h in enumerate(["鍵", "項目", "單位", "情境 A（取代慢）", "情境 B（基準）", "情境 C（取代快）", "標記", "說明"], 1):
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
    f_(H, "A1", "Hist — 歷史財務（US$M；股數百萬股；會計年度＝11 月最後一個週五；來源：10-K FY2025、各季 10-Q 與新聞稿、Q4 FY2026 新聞稿（2026-12-09），逐列出處見 data/facts_adobe.csv）。I 欄＝FY2026 全年（9M26＋Q4'26），模型中「近四季」比率皆取此欄。公式只引用本頁。", bold=True)
    for j, h in enumerate(["項目", "鍵"] + HLAB + ["標記", "來源", "說明／來源誘因"], 1):
        f_(H, f"{L_(j)}2", h, bold=True, fill=HDR)
    hr = {k: 3 + i for i, (k, *_r) in enumerate(HIST)}
    for key, lab, vals, tag in HIST:
        rr = hr[key]
        f_(H, f"A{rr}", lab)
        f_(H, f"B{rr}", key)
        for c, sf, v in zip(HCOLS, HSUF, vals):
            if v == "sum":
                f_(H, f"{c}{rr}", f"=M{rr}+G{rr}", "#,##0.000")
            elif isinstance(v, str):
                f_(H, f"{c}{rr}", v.format(r=rr, c=c, **hr), "#,##0.000")
            elif v is None:
                f_(H, f"{c}{rr}", "未找到")
            else:
                f_(H, f"{c}{rr}", v, "#,##0.000" if abs(v) < 1e5 else "#,##0", blue=True)
            if v is not None or c == "I":
                addname(wb, f"h_{key}_{sf}", f"Hist!${c}${rr}")
        f_(H, f"N{rr}", tag)
        f_(H, f"O{rr}", "10-K FY2025／各季 10-Q 與新聞稿；Q4'26 為 2026-12-09 8-K 附件 99.1（facts_adobe.csv）")
        if tag == "Interested-party":
            f_(H, f"P{rr}", "來源誘因：公司自訂 non-GAAP 或 KPI 口徑，傾向呈現成長與獲利改善；定義可變更（例：AI-first ARR、Total Adobe ARR）")
        elif key == "termfee":
            f_(H, f"P{rr}", "10-K FY2024 合併損益表單獨列示（Figma 合併案終止，支付 10 億美元）；非經常項目，不進預測與費用率")
        elif key in ("ngcogs", "ngopx", "amcogs", "oneoff", "amort", "othinc"):
            f_(H, f"P{rr}", "推估或差額（Derived）：由公司揭露的 GAAP 與非 GAAP 調節表推算，非公司直接揭露")
        elif key in ("seg_dm", "seg_dx", "seg_pa"):
            f_(H, f"P{rr}", "FY2026 起公司改為單一應報導分部；舊分部只作對照，不建模")
    rr = 3 + len(HIST) + 1
    f_(H, f"A{rr}", "核對：CMP＋BP&C＋其他訂閱 − 訂閱合計（應為 0）", bold=True)
    f_(H, f"A{rr + 1}", "核對：訂閱＋產品＋服務 − 營收合計（應為 0）", bold=True)
    f_(H, f"A{rr + 2}", "核對：營收 − 成本 − 研發 − 銷售行銷 − 一般行政 − 攤銷 − 併購終止費 − 營業利益（應為 0）", bold=True)
    f_(H, f"A{rr + 3}", "核對：舊分部（Digital Media＋Digital Experience＋Publishing and Advertising）− 營收（FY2023–FY2025；應為 0）", bold=True)
    for c in HCOLS:
        f_(H, f"{c}{rr}", f"=IFERROR({c}{hr['cmp']}+{c}{hr['bpc']}+{c}{hr['osub']}-{c}{hr['sub']},\"n/a\")", "0.000")
        f_(H, f"{c}{rr + 1}", f"=IFERROR({c}{hr['sub']}+{c}{hr['prod']}+{c}{hr['svc']}-{c}{hr['rev']},\"n/a\")", "0.000")
        f_(H, f"{c}{rr + 2}", f"=IFERROR({c}{hr['rev']}-{c}{hr['cogs']}-{c}{hr['rd']}-{c}{hr['sm']}-{c}{hr['ga']}-{c}{hr['amort']}-{c}{hr['termfee']}-{c}{hr['oi']},\"n/a\")", "0.000")
    for c in "CDE":
        f_(H, f"{c}{rr + 3}", f"={c}{hr['seg_dm']}+{c}{hr['seg_dx']}+{c}{hr['seg_pa']}-{c}{hr['rev']}", "0.000")
    H.column_dimensions["A"].width = 52
    # ───────── Q4E ─────────
    Q = W["Q4E"]
    f_(Q, "A1", "Q4E — Q4 FY2026 實績（US$M；單季；三情境相同；Q4 於 2026-11-27 結束，2026-12-09 公布）。v0.3 起本頁各列直接讀 Hist 頁 Q4'26 實績（8-K 附件 99.1）；只有 NOPAT 與 FCFF 依模型稅率與 FCFF 定義計算。", bold=True)
    f_(Q, "A2", "FY2026＝9M26 實績（Hist）＋本頁＝全年實績；Q4 的 FCFF 為 DCF 的第一期（評價日 2026-08-28 至 FY2026 結束日 2026-11-27，折現期中點）。評價日維持 Q3 資產負債表日，因為期末流通股數要等 10-K（預計 2027-01）。")
    for j, h in enumerate(["項目", "Q4 FY2026（實績）", "說明"], 1):
        f_(Q, f"{L_(j)}4", h, bold=True, fill=HDR)
    q = Q4

    def qrow(k, lab, fm, nf="#,##0.0", note=""):
        f_(Q, f"A{q[k]}", lab)
        f_(Q, f"B{q[k]}", fm, nf)
        if note:
            f_(Q, f"C{q[k]}", note)
    qrow("cmp", "CMP 訂閱營收", "=h_cmp_q426", note="新聞稿 4.70B（四捨五入到 1,000 萬美元；= Creativity 3.01B＋CXO 1.69B）；年增 11%")
    qrow("bpc", "BP&C 訂閱營收", "=h_bpc_q426", note="新聞稿 1.95B（FY2027 起改名 Productivity）；年增 14%")
    qrow("osub", "其他訂閱營收", "=h_osub_q426", note="訂閱合計 6,675 − 兩客群 6,650（Derived）")
    qrow("sub", "訂閱營收合計", f"=B{q['cmp']}+B{q['bpc']}+B{q['osub']}")
    qrow("prod", "產品營收", "=h_prod_q426")
    qrow("svc", "服務與其他營收", "=h_svc_q426")
    qrow("rev", "營收合計", f"=B{q['sub']}+B{q['prod']}+B{q['svc']}", note="新聞稿 6,866；Q3 時公司指引 6,800–6,850")
    qrow("ngcogs", "非 GAAP 營業成本（推估）", "=h_ngcogs_q426", note="GAAP 成本 − 調節項比例×調節總額（Hist 頁）")
    qrow("ngopx", "非 GAAP 營業費用（推估）", "=h_ngopx_q426")
    qrow("ngop", "非 GAAP 營業利益", f"=B{q['rev']}-B{q['ngcogs']}-B{q['ngopx']}", note="＝公司揭露 3,046（非 GAAP 營業利益率 44.4%）")
    qrow("sbc", "股票薪酬（現金流量表）", "=h_sbc_q426")
    qrow("adj", "非 GAAP 調節其他項（差額）", f"=B{q['ngop']}-B{q['ebit']}-B{q['sbc']}-B{q['restr']}", note="非 GAAP 營業利益 − GAAP 營業利益 − SBC − 一次性項目")
    qrow("restr", "一次性項目（重組 44、併購相關 22）", "=h_oneoff_q426")
    qrow("cogs", "營業成本（GAAP）", "=h_cogs_q426")
    qrow("ebit", "營業利益（GAAP）", "=h_oi_q426")
    qrow("oth", "營業外收支淨額（利息費用、投資損益、其他收入）", "=h_nonop_q426")
    qrow("pt", "稅前利益", "=h_pt_q426")
    qrow("tax", "所得稅", "=h_tx_q426")
    qrow("ni", "稅後淨利（GAAP）", "=h_ni_q426")
    qrow("da", "折舊與攤銷", "=h_da_q426")
    qrow("cx", "資本支出", "=h_ppe_q426")
    qrow("nwc", "營運資金流入（遞延營收變動）", "=h_ddr_q426")
    qrow("nopat", "NOPAT（模型稅率）", f"=IF(B{q['ebit']}>0,B{q['ebit']}*(1-tax),B{q['ebit']})")
    qrow("fcff", "FCFF（SBC 費用化；sbc_ab＝1 時加回）", f"=B{q['nopat']}+B{q['da']}-B{q['cx']}+B{q['nwc']}+sbc_ab*B{q['sbc']}", note="第一期 DCF 現金流（折現期中點）；依模型 FCFF 定義由實績項目組成")
    qrow("fcf", "自由現金流（營業現金流 − 資本支出）", "=h_cfo_q426-h_ppe_q426", note="營業現金流 2,802 − 資本支出 50")
    qrow("bb", "回購", "=bb_q4")
    qrow("cash", "期末現金與短期投資", "=h_cashinv_q426", note="現金 4,726＋短期投資 1,221（另有 Q4 償債 250、併購 296）")
    qrow("ngeps", "非 GAAP EPS（US$）", "=h_ngeps_q426")
    qrow("eps", "GAAP EPS（US$）", "=h_eps_q426")
    Q.column_dimensions["A"].width = 46
    Q.column_dimensions["C"].width = 60
    # ───────── Thesis ─────────
    T = W["Thesis"]
    f_(T, "A1", "Thesis — 命題模組（原型 S：按席位計價）：核心訂閱＝席位指數 × 單價指數 ×（FY2026 基期）；席位淨成長扣除「生成式工具取代率 × 可被取代占比」＝侵蝕；AI-first 營收（Firefly、AI 加值方案）按生成請求計價＝增量；AI 淨效果＝AI-first 營收 − 席位取代損失 − 增量推論成本。US$M。", bold=True)
    f_(T, "A2", "推論成本：每請求 token 當量取 Tokenomics 文字任務工作負載（Adobe 未揭露 token；Firefly 為圖像／影片生成，無 Tokenomics 登錄，標 Analogy 並待 AI供應鏈 登錄）× 市場價（組合價）÷ 成功率；內嵌（未計價）AI 成本另計，兩者只扣增量（基期已含在近四季成本率）。價格年降標「待 AI供應鏈 登錄」。")
    f_(T, "A4", "有效 token 價格與每請求成本（US$；所有情境共用）", bold=True)
    pr = {"pf": 5, "pc": 6, "po": 7, "cost0": 8}
    for k, lab, fm, nf in [("pf", "有效新鮮輸入價（US$／百萬 token；組合價，route＝1 時全 Luna）", "=IF(route=1,tkp_fL,mix_L*tkp_fL+mix_T*tkp_fT+mix_S*tkp_fS)", "0.0000"),
                           ("pc", "有效快取輸入價", "=IF(route=1,tkp_cL,mix_L*tkp_cL+mix_T*tkp_cT+mix_S*tkp_cS)", "0.0000"),
                           ("po", "有效輸出價", "=IF(route=1,tkp_oL,mix_L*tkp_oL+mix_T*tkp_oT+mix_S*tkp_oS)", "0.0000"),
                           ("cost0", "每生成請求推論成本（FY2026 價格；US$）＝倍數×(新鮮×價＋快取×價＋輸出×價)÷10^6 × 價格倍數 ÷ 成功率",
                            "=ctx_m*(tok_fresh*C5+tok_cache*C6+tok_dec*C7)/1000000*tk_pscale/succ", "0.00000")]:
        f_(T, f"A{pr[k]}", lab)
        f_(T, f"C{pr[k]}", fm, nf)
    addname(wb, "tk_cost0", "Thesis!$C$8")
    f_(T, "A9", "對照：每生成請求售價（US$）／推論成本占售價比")
    f_(T, "C9", "=price_0", "0.0000")
    f_(T, "D9", "=C8/price_0", "0.0%")
    f_(T, "A10", "推論成本是否吃掉單價：FY2026 價格下每請求推論成本占售價比（右）；損益兩平單價見各情境區塊「損益兩平每請求單價」")
    f_(T, "A11", "內嵌（未計價）AI 成本：FY2026 占營收 ＝ In 頁 emb_pct；使用量年增 emb_g；token 價格年變動 pd_tok（待 AI供應鏈 登錄）")
    for s in SC:
        R = TB[s]
        f_(T, f"A{R['title']}", f"{SCN_NAME[s]}：命題模組", bold=True)
        labels = {"yr": "年度", "n": "年數（自 FY2026 起）",
                  "sgc": "CMP 席位淨成長（不含 AI 取代；FY2027→FY2032 線性）", "ec": "CMP 席位被生成式工具取代的年侵蝕＝取代率 × 可被取代占比", "S0c": "CMP 席位指數（無侵蝕路徑；FY2026＝1）",
                  "Sc": "CMP 席位指數（含侵蝕）", "Pc": "CMP 每席位單價指數", "pfc": "CMP 核心訂閱基期（FY2026 核心＋Semrush 年化增量；US$M）", "corec": "CMP 核心訂閱營收（US$M）＝基期 × 席位指數 × 單價指數",
                  "sgb": "BP&C 席位淨成長（不含 AI 取代）", "eb": "BP&C 席位被取代的年侵蝕", "S0b": "BP&C 席位指數（無侵蝕路徑）", "Sb": "BP&C 席位指數（含侵蝕）", "Pb": "BP&C 每席位單價指數",
                  "coreb": "BP&C 核心訂閱營收（US$M）", "arr": "AI-first ARR（年底；US$M；公司自訂指標）", "gai": "AI-first ARR 年增", "aiRev": "AI 增量：AI-first 營收（US$M）＝年初與年底 ARR 平均",
                  "price": "每生成請求單價（US$）", "req": "生成請求量（百萬次）＝AI-first 營收 ÷ 單價", "cmp": "CMP 訂閱營收（US$M）＝核心＋AI-first 營收 × 占比", "bpc": "BP&C 訂閱營收（US$M）",
                  "osub": "其他訂閱營收（US$M）", "sub": "訂閱營收合計（US$M）", "prod": "產品營收（US$M）", "svc": "服務與其他營收（US$M）", "rev": "營收合計（US$M）", "gr": "營收年增率",
                  "loss": "AI 侵蝕：席位被取代的營收損失（US$M，累積）", "cpt": "每請求推論成本（US$，含價格年變動）", "pcost": "AI-first 請求的推論成本（US$M）",
                  "emb": "內嵌（未計價）AI 推論成本（US$M）", "inc": "增量推論成本（US$M）＝(請求成本 − FY2026) ＋ (內嵌 − 基期成本率已含部分)",
                  "net": "AI 淨效果（US$M）＝AI-first 營收 − 席位取代損失 − 增量推論成本", "brk": "損益兩平每請求單價（US$；使 AI 淨效果＝0）",
                  "share": "推論成本（請求＋內嵌）占非 GAAP 營業成本比", "chk": "檢查：營收 − (核心 CMP＋核心 BP&C＋AI-first＋第 53 週＋其他訂閱＋產品＋服務)",
                  "wk": "第 53 週營收增量（只在 FY2027；依 FY2026 兩客群占比分攤到 CMP 與 BP&C；US$M）"}
        for k, lab in labels.items():
            f_(T, f"A{R[k]}", lab)
        for y in range(2025, 2033):
            c, pc = YC[y], YC[y - 1]
            n = f"{c}{R['n']}"
            if y == 2025:
                f_(T, f"{c}{R['yr']}", "FY2025A", bold=True)
                f_(T, f"{c}{R['cmp']}", "=h_cmp_25", "#,##0.0")
                f_(T, f"{c}{R['bpc']}", "=h_bpc_25", "#,##0.0")
                f_(T, f"{c}{R['osub']}", "=h_osub_25", "#,##0.0")
                f_(T, f"{c}{R['sub']}", "=h_sub_25", "#,##0.0")
                f_(T, f"{c}{R['prod']}", "=h_prod_25", "#,##0.0")
                f_(T, f"{c}{R['svc']}", "=h_svc_25", "#,##0.0")
                f_(T, f"{c}{R['rev']}", "=h_rev_25", "#,##0.0")
                continue
            f_(T, f"{c}{R['yr']}", f"FY{y}{'E' if y >= 2027 else 'A'}", bold=True)
            f_(T, f"{c}{R['n']}", y - 2026)
            if y == 2026:
                for k in ("S0c", "Sc", "Pc", "S0b", "Sb", "Pb"):
                    f_(T, f"{c}{R[k]}", 1, "0.0000")
                f_(T, f"{c}{R['corec']}", f"=h_cmp_9m26+Q4E!B{Q4['cmp']}-ai_rev_26*ai_sh_c", "#,##0.0")
                f_(T, f"{c}{R['pfc']}", f"={c}{R['corec']}+sem_arr*(1-sem_mo/12)", "#,##0.0")
                f_(T, f"{c}{R['coreb']}", f"=h_bpc_9m26+Q4E!B{Q4['bpc']}-ai_rev_26*(1-ai_sh_c)", "#,##0.0")
                f_(T, f"{c}{R['arr']}", "=ai_arr_26", "#,##0.0")
                f_(T, f"{c}{R['aiRev']}", "=ai_rev_26", "#,##0.0")
                f_(T, f"{c}{R['price']}", "=price_0", "0.0000")
                f_(T, f"{c}{R['cmp']}", f"=h_cmp_9m26+Q4E!B{Q4['cmp']}", "#,##0.0")
                f_(T, f"{c}{R['bpc']}", f"=h_bpc_9m26+Q4E!B{Q4['bpc']}", "#,##0.0")
                f_(T, f"{c}{R['osub']}", f"=h_osub_9m26+Q4E!B{Q4['osub']}", "#,##0.0")
                f_(T, f"{c}{R['prod']}", f"=h_prod_9m26+Q4E!B{Q4['prod']}", "#,##0.0")
                f_(T, f"{c}{R['svc']}", f"=h_svc_9m26+Q4E!B{Q4['svc']}", "#,##0.0")
                f_(T, f"{c}{R['loss']}", 0, "#,##0.0")
                f_(T, f"{c}{R['wk']}", 0, "#,##0.0")
            else:
                f_(T, f"{c}{R['sgc']}", f"=sg_c27+(sg_c32-sg_c27)*({n}-1)/5", "0.0%")
                f_(T, f"{c}{R['ec']}", f"=repl_{s}*exp_c", "0.00%")
                f_(T, f"{c}{R['S0c']}", f"={pc}{R['S0c']}*(1+{c}{R['sgc']})", "0.0000")
                f_(T, f"{c}{R['Sc']}", f"={pc}{R['Sc']}*(1+{c}{R['sgc']}-{c}{R['ec']})", "0.0000")
                f_(T, f"{c}{R['Pc']}", f"={pc}{R['Pc']}*(1+pg_c)", "0.0000")
                f_(T, f"{c}{R['corec']}", f"=$F{R['pfc']}*{c}{R['Sc']}*{c}{R['Pc']}", "#,##0.0")
                f_(T, f"{c}{R['sgb']}", f"=sg_b27+(sg_b32-sg_b27)*({n}-1)/5", "0.0%")
                f_(T, f"{c}{R['eb']}", f"=repl_{s}*exp_b", "0.00%")
                f_(T, f"{c}{R['S0b']}", f"={pc}{R['S0b']}*(1+{c}{R['sgb']})", "0.0000")
                f_(T, f"{c}{R['Sb']}", f"={pc}{R['Sb']}*(1+{c}{R['sgb']}-{c}{R['eb']})", "0.0000")
                f_(T, f"{c}{R['Pb']}", f"={pc}{R['Pb']}*(1+pg_b)", "0.0000")
                f_(T, f"{c}{R['coreb']}", f"=$F{R['coreb']}*{c}{R['Sb']}*{c}{R['Pb']}", "#,##0.0")
                f_(T, f"{c}{R['gai']}", f"=g_ai27_{s}+(g_ai32_{s}-g_ai27_{s})*({n}-1)/5", "0.0%")
                f_(T, f"{c}{R['arr']}", f"={pc}{R['arr']}*(1+{c}{R['gai']})", "#,##0.0")
                f_(T, f"{c}{R['aiRev']}", f"=AVERAGE({pc}{R['arr']},{c}{R['arr']})", "#,##0.0")
                f_(T, f"{c}{R['price']}", f"=price_0*(1+dp_{s})^{n}*tk_pscale^link_pass", "0.0000")
                f_(T, f"{c}{R['wk']}", "=wk_extra" if y == 2027 else 0, "#,##0.0")
                f_(T, f"{c}{R['cmp']}", f"={c}{R['corec']}+{c}{R['aiRev']}*ai_sh_c+{c}{R['wk']}*h_cmp_ltm/(h_cmp_ltm+h_bpc_ltm)", "#,##0.0")
                f_(T, f"{c}{R['bpc']}", f"={c}{R['coreb']}+{c}{R['aiRev']}*(1-ai_sh_c)+{c}{R['wk']}*h_bpc_ltm/(h_cmp_ltm+h_bpc_ltm)", "#,##0.0")
                f_(T, f"{c}{R['osub']}", f"={pc}{R['osub']}*(1+g_osub)", "#,##0.0")
                f_(T, f"{c}{R['prod']}", f"={pc}{R['prod']}*(1+g_prod)", "#,##0.0")
                f_(T, f"{c}{R['svc']}", f"={pc}{R['svc']}*(1+g_svc)", "#,##0.0")
                f_(T, f"{c}{R['loss']}", f"=$F{R['pfc']}*({c}{R['S0c']}-{c}{R['Sc']})*{c}{R['Pc']}+$F{R['coreb']}*({c}{R['S0b']}-{c}{R['Sb']})*{c}{R['Pb']}", "#,##0.0")
            f_(T, f"{c}{R['sub']}", f"={c}{R['cmp']}+{c}{R['bpc']}+{c}{R['osub']}", "#,##0.0")
            f_(T, f"{c}{R['rev']}", f"={c}{R['sub']}+{c}{R['prod']}+{c}{R['svc']}", "#,##0.0")
            f_(T, f"{c}{R['gr']}", f"={c}{R['rev']}/{pc}{R['rev']}-1", "0.0%")
            f_(T, f"{c}{R['req']}", f"={c}{R['aiRev']}/{c}{R['price']}", "#,##0.0")
            f_(T, f"{c}{R['cpt']}", f"=tk_cost0*(1+pd_tok)^{n}", "0.00000")
            f_(T, f"{c}{R['pcost']}", f"={c}{R['req']}*{c}{R['cpt']}", "#,##0.00")
            f_(T, f"{c}{R['emb']}", f"=emb_pct*$F{R['rev']}*((1+emb_g)*(1+pd_tok))^{n}*IF({n}>0,tk_pscale,1)", "#,##0.0")
            f_(T, f"{c}{R['inc']}", f"=({c}{R['pcost']}-$F{R['pcost']})+({c}{R['emb']}-emb_pct*{c}{R['rev']})", "#,##0.0")
            f_(T, f"{c}{R['net']}", f"={c}{R['aiRev']}-{c}{R['loss']}-{c}{R['inc']}", "#,##0.0")
            f_(T, f"{c}{R['brk']}", f"=IFERROR(({c}{R['loss']}+{c}{R['inc']})/{c}{R['req']},\"n/m\")", "0.0000")
            core_sum = f"{c}{R['corec']}+{c}{R['coreb']}+{c}{R['aiRev']}+{c}{R['wk']}"
            f_(T, f"{c}{R['chk']}", f"={c}{R['rev']}-({core_sum}+{c}{R['osub']}+{c}{R['prod']}+{c}{R['svc']})", "0.000")
            f_(T, f"{c}{R['share']}", f"=({c}{R['pcost']}+{c}{R['emb']})/PL!{c}{PB[s]['ngcogs']}", "0.0%")
    T.column_dimensions["A"].width = 70
    # ───────── PL ─────────
    P = W["PL"]
    f_(P, "A1", "PL — 損益（GAAP 為主；Non-GAAP 為公司自訂口徑，另列；US$M；EPS US$）。官方報告分部：FY2026 起單一應報導分部（舊分部 Digital Media／Digital Experience／Publishing and Advertising 僅在 Hist 頁對照）；營收線＝CMP、BP&C、其他訂閱、產品、服務與其他（segments.json）。", bold=True)
    f_(P, "A2", "FY2023A–FY2025A 為實績（Hist 頁）；FY2026＝9M 實績＋Q4 實績（Q4E 頁；全年實績）；FY2027E 起為模型（FY2027 含第 53 週約 520）（三情境 A／B／C 並列；非 GAAP 營業利益依增量利益率）。會計年度＝11 月最後一個週五。最下方為標準損益表（情境 B）。")
    cf = W["CF"]
    f_(cf, "A1", "CF — 現金流與 DCF（FCFF＝NOPAT＋折舊攤銷 − 資本支出＋營運資金流入；股票薪酬不加回，加回只作敏感度）。US$M；DCF 折現到評價日 2026-08-28（期中慣例），FY2026 欄為 Q4 FY2026 單季實績（第一期）。", bold=True)
    f_(cf, "A2", "FY2026 欄的自由現金流為全年實績（9M＋Q4）；DCF 現金流只用 Q4（評價日之後）；年末現金為 FY2026 實績。收支關卡＝FY2026–FY2030 自由現金流減股利（Adobe 無股利）。")
    f_(cf, "A3", "收支關卡：FY2026–FY2030 自由現金流減股利合計（US$M；A／B／C 三情境；正值＝通過）")
    for s, c in zip(SC, "BCD"):
        f_(cf, f"{c}3", f"=C{CB[s]['gate']}", "#,##0")
    f_(cf, "A4", "預測期最低年末現金與投資（US$M；A／B／C）")
    for s, c in zip(SC, "BCD"):
        f_(cf, f"{c}4", f"=C{CB[s]['mincash']}", "#,##0")
    for s in SC:
        R, B_, C_ = PB[s], TB[s], CB[s]
        f_(P, f"A{R['title']}", f"{SCN_NAME[s]}：損益表（GAAP；US$M；EPS 為 US$）", bold=True)
        pl_labels = {"yr": "年度", "cmp": "創意與行銷專業人士（CMP）訂閱", "bpc": "商務專業人士與消費者（BP&C）訂閱", "osub": "其他訂閱", "sub": "訂閱合計", "prod": "產品", "svc": "服務與其他",
                     "rev": "營收", "g": "營收年增率", "chk": "檢查：CMP＋BP&C＋其他訂閱 − 訂閱合計", "chk2": "檢查：訂閱＋產品＋服務 − 營收合計",
                     "cogs": "營業成本（GAAP）", "gp": "毛利（GAAP）", "gm": "毛利率（GAAP）", "opx": "營業費用（GAAP，含重組）", "ebit": "營業利益（GAAP）",
                     "ebitm": "營業利益率（GAAP）", "oth": "其他收入（淨利息與其他）", "pt": "稅前利益", "tax": "所得稅", "ni": "稅後淨利（GAAP）", "nim": "淨利率（GAAP）",
                     "eps": "EPS（GAAP 稀釋，US$）", "nig": "淨利年增率", "sh": "稀釋股數（百萬股；年平均）", "she": "期末稀釋股數（百萬股；EPS 口徑）",
                     "ngcogs": "非 GAAP 營業成本（含增量 AI 推論）", "ngopx": "非 GAAP 營業費用", "ngop": "非 GAAP 營業利益（公司口徑）", "ngopm": "非 GAAP 營業利益率",
                     "sbc": "股票薪酬", "adj": "非 GAAP 調節其他項（收購攤銷、收購費用、SBC 雇主稅等）", "restr": "一次性項目（重組、商譽減損、或有損失、併購費）", "ngeps": "非 GAAP 稀釋 EPS（US$）",
                     "inf": "增量 AI 推論成本（已含於非 GAAP 營業成本）"}
        for k, lab in pl_labels.items():
            f_(P, f"A{R[k]}", lab)
        hist_col = {2023: "C", 2024: "D", 2025: "E"}
        for y in YEARS:
            c = YC[y]
            pc = YC[y - 1] if y > 2023 else None
            f_(P, f"{c}{R['yr']}", f"FY{y}{'A' if y <= 2026 else 'E'}", bold=True)
            hs = {2023: "23", 2024: "24", 2025: "25"}.get(y)
            if y <= 2025:
                H_ = lambda k: f"h_{k}_{hs}"
                for k_ in ("cmp", "bpc", "osub", "prod", "svc"):
                    f_(P, f"{c}{R[k_]}", f"={H_(k_)}", "#,##0.0")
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
                f_(P, f"{c}{R['restr']}", f"={H_('oneoff')}", "#,##0.0")
                f_(P, f"{c}{R['chk2']}", f"={c}{R['sub']}+{c}{R['prod']}+{c}{R['svc']}-h_rev_{hs}", "0.000")
                for k in ("ngcogs", "ngopx", "adj", "inf"):
                    f_(P, f"{c}{R[k]}", "未找到")
                f_(P, f"{c}{R['ngeps']}", f"={H_('ngeps')}", "0.00")
                f_(P, f"{c}{R['she']}", "未找到")
                f_(P, f"{c}{R['gp']}", f"={c}{R['rev']}-{c}{R['cogs']}", "#,##0.0")
            elif y == 2026:
                for k_ in ("cmp", "bpc", "osub", "prod", "svc"):
                    f_(P, f"{c}{R[k_]}", f"=Thesis!{c}{B_[k_]}", "#,##0.0")
                f_(P, f"{c}{R['chk2']}", f"={c}{R['sub']}+{c}{R['prod']}+{c}{R['svc']}-{c}{R['rev']}", "0.000")
                f_(P, f"{c}{R['cogs']}", f"=h_cogs_9m26+Q4E!B{Q4['cogs']}", "#,##0.0")
                f_(P, f"{c}{R['ebit']}", f"=h_oi_9m26+Q4E!B{Q4['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['opx']}", f"={c}{R['gp']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['gp']}", f"={c}{R['rev']}-{c}{R['cogs']}", "#,##0.0")
                f_(P, f"{c}{R['oth']}", f"=(h_pt_9m26-h_oi_9m26)+Q4E!B{Q4['oth']}", "#,##0.0")
                f_(P, f"{c}{R['pt']}", f"={c}{R['ebit']}+{c}{R['oth']}", "#,##0.0")
                f_(P, f"{c}{R['tax']}", f"=h_tx_9m26+Q4E!B{Q4['tax']}", "#,##0.0")
                f_(P, f"{c}{R['ni']}", f"={c}{R['pt']}-{c}{R['tax']}", "#,##0.0")
                f_(P, f"{c}{R['she']}", "=sh_eps0", "#,##0.0")
                f_(P, f"{c}{R['sh']}", "=AVERAGE(h_dsh_q126,h_dsh_q226,h_dsh_q326,sh_eps0)", "#,##0.0")
                f_(P, f"{c}{R['eps']}", "=h_eps_ltm", "0.00")
                f_(P, f"{c}{R['ngop']}", f"=h_ngoi_9m26+Q4E!B{Q4['ngop']}", "#,##0.0")
                f_(P, f"{c}{R['ngcogs']}", f"=h_ngcogs_9m26+Q4E!B{Q4['ngcogs']}", "#,##0.0")
                f_(P, f"{c}{R['ngopx']}", f"=h_ngopx_9m26+Q4E!B{Q4['ngopx']}", "#,##0.0")
                f_(P, f"{c}{R['sbc']}", f"=h_sbc_9m26+Q4E!B{Q4['sbc']}", "#,##0.0")
                f_(P, f"{c}{R['restr']}", f"=h_oneoff_9m26+Q4E!B{Q4['restr']}", "#,##0.0")
                f_(P, f"{c}{R['adj']}", f"={c}{R['ngop']}-{c}{R['ebit']}-{c}{R['sbc']}-{c}{R['restr']}", "#,##0.0")
                f_(P, f"{c}{R['ngeps']}", "=h_ngeps_ltm", "0.00")
                f_(P, f"{c}{R['inf']}", 0, "#,##0.0")
            else:
                n_ = f"Thesis!{c}{B_['n']}"
                for k_ in ("cmp", "bpc", "osub", "prod", "svc"):
                    f_(P, f"{c}{R[k_]}", f"=Thesis!{c}{B_[k_]}", "#,##0.0")
                f_(P, f"{c}{R['chk2']}", f"={c}{R['sub']}+{c}{R['prod']}+{c}{R['svc']}-{c}{R['rev']}", "0.000")
                f_(P, f"{c}{R['inf']}", f"=Thesis!{c}{B_['inc']}", "#,##0.0")
                f_(P, f"{c}{R['ngcogs']}", f"=ng_cogs*{c}{R['rev']}+{c}{R['inf']}", "#,##0.0")
                f_(P, f"{c}{R['ngop']}", f"=h_ngoi_ltm+inc_m*({c}{R['rev']}-h_rev_ltm)-{c}{R['inf']}", "#,##0.0")
                f_(P, f"{c}{R['ngopx']}", f"={c}{R['rev']}-{c}{R['ngcogs']}-{c}{R['ngop']}", "#,##0.0")
                f_(P, f"{c}{R['sbc']}", f"=h_sbc_ltm+sbc_inc*({c}{R['rev']}-h_rev_ltm)", "#,##0.0")
                f_(P, f"{c}{R['adj']}", f"=adj_pct*{c}{R['rev']}", "#,##0.0")
                f_(P, f"{c}{R['restr']}", 0, "#,##0.0")
                f_(P, f"{c}{R['ebit']}", f"={c}{R['ngop']}-{c}{R['sbc']}-{c}{R['adj']}", "#,##0.0")
                f_(P, f"{c}{R['cogs']}", f"={c}{R['ngcogs']}+cogs_adj_sh*({c}{R['sbc']}+{c}{R['adj']})", "#,##0.0")
                f_(P, f"{c}{R['gp']}", f"={c}{R['rev']}-{c}{R['cogs']}", "#,##0.0")
                f_(P, f"{c}{R['opx']}", f"={c}{R['gp']}-{c}{R['ebit']}", "#,##0.0")
                f_(P, f"{c}{R['oth']}", f"=int_y*CF!{pc}{C_['cash']}-ie_0", "#,##0.0")
                f_(P, f"{c}{R['pt']}", f"={c}{R['ebit']}+{c}{R['oth']}", "#,##0.0")
                f_(P, f"{c}{R['tax']}", f"=MAX(0,{c}{R['pt']})*tax", "#,##0.0")
                f_(P, f"{c}{R['ni']}", f"={c}{R['pt']}-{c}{R['tax']}", "#,##0.0")
                f_(P, f"{c}{R['she']}", f"={pc}{R['she']}+({c}{R['sbc']}-CF!{c}{C_['bb']})/(px*(1+ke)^({n_}-0.5))", "#,##0.00")
                f_(P, f"{c}{R['sh']}", f"=AVERAGE({pc}{R['she']},{c}{R['she']})", "#,##0.00")
                f_(P, f"{c}{R['eps']}", f"={c}{R['ni']}/{c}{R['sh']}", "0.00")
                f_(P, f"{c}{R['ngeps']}", f"=({c}{R['ngop']}+{c}{R['oth']})*(1-ng_tax)/{c}{R['sh']}", "0.00")
            f_(P, f"{c}{R['sub']}", f"={c}{R['cmp']}+{c}{R['bpc']}+{c}{R['osub']}", "#,##0.0")
            f_(P, f"{c}{R['rev']}", (f"=h_rev_{hs}" if hs else f"={c}{R['sub']}+{c}{R['prod']}+{c}{R['svc']}"), "#,##0.0")
            f_(P, f"{c}{R['chk']}", f"={c}{R['cmp']}+{c}{R['bpc']}+{c}{R['osub']}-" + (f"h_sub_{hs}" if hs else f"{c}{R['sub']}"), "0.000")
            if y > 2023:
                f_(P, f"{c}{R['g']}", f"={c}{R['rev']}/{pc}{R['rev']}-1", "0.0%")
                f_(P, f"{c}{R['nig']}", f'=IF({pc}{R["ni"]}<=0,"n/m",{c}{R["ni"]}/{pc}{R["ni"]}-1)', "0.0%")
            else:
                f_(P, f"{c}{R['g']}", "n/m")
                f_(P, f"{c}{R['nig']}", "n/m")
            f_(P, f"{c}{R['gm']}", f"={c}{R['gp']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['ebitm']}", f"={c}{R['ebit']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['nim']}", f"={c}{R['ni']}/{c}{R['rev']}", "0.0%")
            f_(P, f"{c}{R['ngopm']}", f"={c}{R['ngop']}/{c}{R['rev']}", "0.0%")
        # 修正：FY2023 的 g（無 FY2022 數）已為 n/m
        # ── CF 區塊 ──
        f_(cf, f"A{C_['title']}", f"{SCN_NAME[s]}：現金流與 DCF（US$M）", bold=True)
        cl = {"yr": "年度", "rev": "營收", "gr": "營收年增率", "ebit": "營業利益（GAAP）", "tax": "稅率", "nopat": "NOPAT＝EBIT ×（1 − 稅率）（EBIT 為負時不課稅）", "da": "＋折舊與攤銷",
              "cx": "− 資本支出", "wc": "＋營運資金流入（遞延營收變動代理）", "sbcab": "＋股票薪酬加回（預設 0）", "fcff": "＝無槓桿自由現金流（FCFF；SBC 費用化）",
              "int": "稅後其他收入（現金收益）", "fcf": "自由現金流（現金口徑近似）＝FCFF＋非現金 SBC＋稅後其他收入", "bb": "回購", "cash": "年末現金與投資",
              "t": "折現時點（自評價日，年；期中）", "cf": "DCF 現金流（FY2026 欄＝Q4 2026 單季）", "df": "折現因子", "pv": "現值",
              "spv": "明確期現值合計", "n33": "FY2032 NOPAT × (1＋g)（即 FY2033 NOPAT）", "tv": "終值", "tvdf": "終值折現因子", "tvpv": "終值現值", "ev": "企業價值 EV",
              "nc": "＋淨現金（現金與投資 − 債務）", "eq": "股權價值", "shv": "評價股數（百萬股；含 RSU 扣預期沒收與選擇權）", "ps0": "每股價值（評價日，US$）",
              "ps1": "每股價值（目標時點，US$）", "tvsh": "終值占 EV", "gate": "收支關卡：FY2026–FY2030 自由現金流減股利合計（US$M）", "mincash": "預測期最低年末現金與投資（US$M）",
              "sbcpv": "對照：SBC 稅後現值（含終值；每股，US$，目標時點）",
              "ps1f": "加權用每股價值（目標時點，US$）＝((IF(ev_floor＝1，MAX(0, EV)，EV)＋淨現金)÷股數)×(1＋ke)^t（G9 下限；原始讀數見上方每股價值列）"}
        for k, lab in cl.items():
            f_(cf, f"A{C_[k]}", lab)
        for y in range(2026, 2033):
            c = YC[y]
            pc = YC[y - 1] if y > 2026 else None
            f_(cf, f"{c}{C_['yr']}", f"FY{y}{'（Q4 單季實績）' if y == 2026 else 'E'}", bold=True)
            f_(cf, f"{c}{C_['rev']}", f"=PL!{c}{R['rev']}", "#,##0.0")
            f_(cf, f"{c}{C_['gr']}", f"=PL!{c}{R['g']}", "0.0%")
            f_(cf, f"{c}{C_['tax']}", "=tax", "0.0%")
            if y == 2026:
                for k, qk in (("ebit", "ebit"), ("nopat", "nopat"), ("da", "da"), ("cx", "cx"), ("wc", "nwc"), ("fcff", "fcff")):
                    f_(cf, f"{c}{C_[k]}", f"=Q4E!B{Q4[qk]}", "#,##0.0")
                f_(cf, f"{c}{C_['sbcab']}", f"=sbc_ab*Q4E!B{Q4['sbc']}", "#,##0.0")
                f_(cf, f"{c}{C_['int']}", f"=Q4E!B{Q4['oth']}*(1-IF(Q4E!B{Q4['pt']}>0,tax,0))", "#,##0.0")
                f_(cf, f"{c}{C_['fcf']}", f"=(h_cfo_9m26-h_ppe_9m26)+Q4E!B{Q4['fcf']}", "#,##0.0")
                f_(cf, f"{c}{C_['bb']}", "=bb_q4", "#,##0.0")
                f_(cf, f"{c}{C_['cash']}", f"=Q4E!B{Q4['cash']}", "#,##0.0")
                f_(cf, f"{c}{C_['t']}", "=((fy_end-val_date)/365)/2", "0.000")
                f_(cf, f"{c}{C_['cf']}", f"={c}{C_['fcff']}", "#,##0.0")
            else:
                f_(cf, f"{c}{C_['ebit']}", f"=PL!{c}{R['ebit']}", "#,##0.0")
                f_(cf, f"{c}{C_['nopat']}", f"=IF({c}{C_['ebit']}>0,{c}{C_['ebit']}*(1-{c}{C_['tax']}),{c}{C_['ebit']})", "#,##0.0")
                f_(cf, f"{c}{C_['da']}", f"=da_pct*{c}{C_['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['cx']}", f"=cx_pct*{c}{C_['rev']}", "#,##0.0")
                f_(cf, f"{c}{C_['wc']}", f"=nwc_k*({c}{C_['rev']}-{pc}{C_['rev']})", "#,##0.0")
                f_(cf, f"{c}{C_['sbcab']}", f"=sbc_ab*PL!{c}{R['sbc']}", "#,##0.0")
                f_(cf, f"{c}{C_['fcff']}", f"={c}{C_['nopat']}+{c}{C_['da']}-{c}{C_['cx']}+{c}{C_['wc']}+{c}{C_['sbcab']}", "#,##0.0")
                f_(cf, f"{c}{C_['int']}", f"=PL!{c}{R['oth']}*(1-IF(PL!{c}{R['pt']}>0,tax,0))", "#,##0.0")
                f_(cf, f"{c}{C_['fcf']}", f"={c}{C_['fcff']}+(1-sbc_ab)*PL!{c}{R['sbc']}+{c}{C_['int']}", "#,##0.0")
                f_(cf, f"{c}{C_['bb']}", f"=bb_pct*{c}{C_['fcf']}", "#,##0.0")
                f_(cf, f"{c}{C_['cash']}", f"={pc}{C_['cash']}+{c}{C_['fcf']}-{c}{C_['bb']}", "#,##0.0")
                f_(cf, f"{c}{C_['t']}", f"=(fy_end-val_date)/365+mid+{y - 2027}", "0.000")
                f_(cf, f"{c}{C_['cf']}", f"={c}{C_['fcff']}", "#,##0.0")
            f_(cf, f"{c}{C_['df']}", f"=1/(1+wacc)^{c}{C_['t']}", "0.0000")
            f_(cf, f"{c}{C_['pv']}", f"={c}{C_['cf']}*{c}{C_['df']}", "#,##0.0")
        X = lambda k: f"C{C_[k]}"
        f_(cf, X("spv"), f"=SUM(F{C_['pv']}:L{C_['pv']})", "#,##0.0")
        f_(cf, X("n33"), f"=L{C_['nopat']}*(1+g_tv)", "#,##0.0")
        f_(cf, X("tv"), f"=IF(tv_alt=1,L{C_['fcff']}*(1+g_tv)/(wacc-g_tv),{X('n33')}*(1-g_tv/ronic)/(wacc-g_tv))", "#,##0.0")
        f_(cf, X("tvdf"), "=1/(1+wacc)^((fy_end-val_date)/365+6)", "0.0000")
        f_(cf, X("tvpv"), f"={X('tv')}*{X('tvdf')}", "#,##0.0")
        f_(cf, X("ev"), f"={X('spv')}+{X('tvpv')}", "#,##0.0")
        f_(cf, X("nc"), "=cash_0-debt_0", "#,##0.0")
        f_(cf, X("eq"), f"={X('ev')}+{X('nc')}", "#,##0.0")
        f_(cf, X("shv"), "=sh_val", "0.000")
        f_(cf, X("ps0"), f"={X('eq')}/{X('shv')}", "0.00")
        f_(cf, X("ps1"), f"={X('ps0')}*(1+ke)^t_tgt", "0.00")
        f_(cf, X("ps1f"), f"=(IF(ev_floor=1,MAX(0,{X('ev')}),{X('ev')})+{X('nc')})/{X('shv')}*(1+ke)^t_tgt", "0.00")
        f_(cf, X("tvsh"), f"={X('tvpv')}/{X('ev')}", "0.0%")
        f_(cf, X("gate"), f"=SUM(F{C_['fcf']}:J{C_['fcf']})", "#,##0.0")
        f_(cf, X("mincash"), f"=MIN(F{C_['cash']}:L{C_['cash']})", "#,##0.0")
        f_(cf, X("sbcpv"), f"=((SUMPRODUCT(PL!G{R['sbc']}:L{R['sbc']},G{C_['df']}:L{C_['df']})+Q4E!B{Q4['sbc']}*F{C_['df']})*(1-tax)"
                           f"+PL!L{R['sbc']}*(1+g_tv)*(1-tax)*(1-g_tv/ronic)/(wacc-g_tv)*{X('tvdf')})/{X('shv')}*(1+ke)^t_tgt", "0.00")
    cf.column_dimensions["A"].width = 62
    P.column_dimensions["A"].width = 58
    # 標準損益表（情境 B；HTML 用）
    S0 = SIS
    f_(P, f"A{S0['title']}", "標準損益表（情境 B 基準；GAAP；US$M；EPS US$；FY2023A–FY2026A 實績、FY2027E 起預測）。GAAP 為主，Non-GAAP 為公司自訂口徑（排除股票薪酬、收購攤銷、重組等），列於最後兩列。", bold=True)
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
             "gap", "gap_sbc", "gap_time", "gap_lev", "gap_rer", "gap_mult", "gap_chk", "ab_ps0", "ab_tp", "ab_up", "pe_hubs_now", "san_dcf", "san_ev", "san_rec", "san_g", "san_m27", "san_diag"]
    VR = {k: 6 + i for i, k in enumerate(VKEYS)}
    vw0 = VR["san_diag"] + 3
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
    f_(V, "A2", "DCF：FCFF（NOPAT＋折舊攤銷 − 資本支出＋營運資金流入；股票薪酬不加回）以 WACC 折現到評價日（期中慣例），終值＝NOPAT(FY2033) ×(1 − g ÷ RONIC)÷(WACC − g)，再以 ke 推到目標時點。")
    f_(V, "A3", tf("Comparable 主腿：同業中位 P/S（價格日 " + HI.PPD + f"，{HI.PP_N} 家；最舊同業資料日 ", ("ps_peer_date", "yyyy-mm-dd"), f"，逾期 {HI.PP['n_stale']} 家，見 Recon 第 4 節）× 相對倍數係數 × ADBE 目標時點 TTM 營收 ÷ 基本流通股數。採 P/S 是為了與 P/S／PSG 相對值同口徑（工作單 G6）；不加淨現金（P/S 為股權倍數，G6）；Adobe 無非控制權益；單一分部，不做分部加總。"))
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
    vr("tpdcf", "DCF 目標價（情境加權）", "=" + "+".join(f"tp_w{s}*CF!C{CB[s]['ps1f']}" for s in SC), "0.00",
       fe=f'="情境權重 25／50／25；G9 企業價值下限 0："&IF(MIN(CF!C{CB["A"]["ev"]},CF!C{CB["B"]["ev"]},CF!C{CB["C"]["ev"]})>0,"三情境 EV 皆為正，下限未啟動（加權用每股價值＝原始讀數）","有情境 EV ≤ 0，加權用每股價值以 EV＝0 計（原始讀數見 DCF 彙總）")')
    vr("tpcomp", "Comparable 目標價（同業 P/S 中位數法；情境加權）", "=" + "+".join(f"tp_w{s}*{c}{cmpr['cmpps']}" for s, c in zip(SC, "BCD")), "0.00")
    vr("tp", "目標價（DCF 與 Comparable 加權）", f"=w_dcf*B{VR['tpdcf']}+(1-w_dcf)*B{VR['tpcomp']}", "0.00", fe=tf("DCF 權重 ", ("w_dcf", "0%"), "、Comparable ", ("1-w_dcf", "0%")))
    vr("px", "現價", "=px", "0.00", fe=tf("股價基準日 ", ("px_date", "yyyy-mm-dd"), " 收盤價：全批統一收盤檔（ADBE；Yahoo Finance 日線，未還原股利；檔名見 In 頁 px 列）；v0.1 為 234.79（2026-11-27，Fox Business 與 StockAnalysis 兩處同值）；交易所官方收盤價未取得"))
    vr("cons", "賣方平均目標價（只作對照）", "=c_tp", "0.00", fe="StockAnalysis（S&P Global）2026-10-13，39 位（同 In 頁 c_tp 來源）；只作對照，資料日已逾期")
    vr("up", "上檔空間：加權目標價", f"=B{VR['tp']}/px-1", "+0.0%;-0.0%")
    vr("upc", "上檔空間：Comparable 目標價", f"=B{VR['tpcomp']}/px-1", "+0.0%;-0.0%")
    vr("updcf", "上檔空間：DCF 目標價", f"=B{VR['tpdcf']}/px-1", "+0.0%;-0.0%")
    vr("tier", "上檔空間級距", "=" + tier_f(f"B{VR['up']}"))
    vr("rec_val", "估值評等（依加權目標價上檔空間；五級）", "=" + tier_f(f"B{VR['up']}"), fe="五級固定規則（原則第 24 條）：> +25% 買進、> +50% 強力買進、≥ −25% 中立、≥ −50% 放空、其餘強力放空")
    vr("gatev", "入不敷出判定用：收支關卡（情境 B；FY2026–FY2030 自由現金流減股利合計，US$M）", f"=CF!C{CB['B']['gate']}", "#,##0", fe="＝CF 頁收支關卡（情境 B）；負值＝入不敷出")
    vr("gatechk", "收支關卡判定", f'=IF(B{VR["gatev"]}>=0,"通過（FY2026–FY2030 自由現金流減股利合計為正）","不通過（資金缺口，不得買進）")', fe="先看收支再看估值（原則第 63 條）；合計 ≥ 0 為通過")
    vr("rec", "投資建議", f'=IF(AND(B{VR["gatev"]}<0,OR(B{VR["rec_val"]}="買進",B{VR["rec_val"]}="強力買進")),"收支不足",B{VR["rec_val"]})', fe="收支關卡未過時不得為買進（原則第 63 條）")
    vr("per", "期間：折現期間（評價日起）／持有期間（股價基準日起）（年）", "=t_tgt", "0.00", "=t_hold", fe=tf("評價日 ", ("val_date", "yyyy-mm-dd"), " → 目標時點 ", ("tp_date", "yyyy-mm-dd"), "；上檔空間不是年化報酬"))
    vr("gate_all", "收支關卡：FY2026–FY2030 自由現金流減股利合計（US$M；情境 A／B／C）", f"=CF!C{CB['A']['gate']}", "#,##0", f"=CF!C{CB['B']['gate']}", f"=CF!C{CB['C']['gate']}")
    vr("tvsh2", "DCF 終值占 EV（情境 A／B／C；超過約 80% 標示）", f"=CF!C{CB['A']['tvsh']}", "0.0%", f"=CF!C{CB['B']['tvsh']}", f"=CF!C{CB['C']['tvsh']}",
       fe=f'=IF(MAX(B{VR["tvsh2"]}:D{VR["tvsh2"]})>0.8,"超過 80%：估值對永續成長與 WACC 高度敏感","未超過 80%")')
    vr("bdist", "距最近評等界線（百分點；上檔空間 − 界線）／最近界線", f"=MIN(ABS(B{VR['up']}-0.5),ABS(B{VR['up']}-0.25),ABS(B{VR['up']}+0.25),ABS(B{VR['up']}+0.5))*100", "0.0",
       f'=IF(ABS(B{VR["up"]}-0.5)=B{VR["bdist"]}/100,"+50%",IF(ABS(B{VR["up"]}-0.25)=B{VR["bdist"]}/100,"+25%",IF(ABS(B{VR["up"]}+0.25)=B{VR["bdist"]}/100,"−25%","−50%")))',
       fe=f'=IF(B{VR["bdist"]}<5,"距評等界線不足 5 個百分點：評等對輸入微小變動敏感，翻轉條件見 Recon 與 Sens","距評等界線 5 個百分點以上")')
    vr("uattr", "上檔空間三段歸因：DCF 貢獻／未調整 Comparable 貢獻（係數＝1）／相對倍數調整", f"=w_dcf*B{VR['updcf']}", "+0.0%;-0.0%", f"=(1-w_dcf)*((B{VR['tpcomp']}/rel_mult)/px-1)",
       f"=B{VR['up']}-B{VR['uattr']}-C{VR['uattr']}", fe="相對倍數係數取 相對倍數歷史讀數的幾何平均基準（Derived，P/S 與 PSG 兩讀數幾何平均），第三項即其貢獻；Sens 有 P/S 單讀數、PSG 單讀數、歷史低、歷史高四案")
    vr("dep", "加權目標價中 DCF／Comparable 各占的美元", f"=w_dcf*B{VR['tpdcf']}", "0.00", f"=(1-w_dcf)*B{VR['tpcomp']}")
    vr("scen", "情境加權目標價（各情境 DCF 與 Comparable 加權；US$；情境 A／B／C）",
       f"=w_dcf*CF!C{CB['A']['ps1f']}+(1-w_dcf)*B{cmpr['cmpps']}", "0.00", f"=w_dcf*CF!C{CB['B']['ps1f']}+(1-w_dcf)*C{cmpr['cmpps']}", f"=w_dcf*CF!C{CB['C']['ps1f']}+(1-w_dcf)*D{cmpr['cmpps']}",
       fe=f'=IF(ABS(tp_wA*B{VR["scen"]}+tp_wB*C{VR["scen"]}+tp_wC*D{VR["scen"]}-B{VR["tp"]})<0.005,"依情境權重加權後與加權目標價一致","與加權目標價不一致")')
    vr("perel", "現行相對倍數：ADBE 現價日 P/S ÷ 同業中位數／隱含重估（係數 ÷ 現行 − 1）", "=rel_ps_now", "0.00", "=rel_mult/B" + str(VR["perel"]) + "-1", nfc="+0.0%;-0.0%",
       fe=tf("ADBE 現價日 P/S 對同業中位數 ", ("rel_ps_now", "0.00"), " 倍；相對倍數係數基準 ", ("rel_mult", "0.00"), "（P/S 歷史讀數與前瞻 PSG 讀數幾何平均，Derived）；P/S 單讀數 ", ("rm_ps", "0.00"), "、前瞻 PSG 讀數 ", ("rm_psg_fwd", "0.00"), "、工具 TTM 法 PSG 讀數 ", ("rm_psg", "0.00")))
    vr("gap", "DCF 與 Comparable 落差（每股，US$；Comparable − DCF，情境加權）", f"=B{VR['tpcomp']}-B{VR['tpdcf']}", "+0.00;-0.00", fe="以下五列公式分解，合計等於本列（工作單 G2.8、G12 第 3 條；P/S 口徑）")
    sbcw = "(" + "+".join(f"tp_w{s}*CF!C{CB[s]['sbcpv']}" for s in SC) + ")"
    vr("gap_sbc", "落差分解 1：股票薪酬（＝DCF 加回版 − DCF 標準版；DCF 費用化、P/S 主腿為股權口徑不扣股票薪酬；SBC 稅後現值每股）", f"={sbcw}", "+0.00;-0.00",
       fe="股票薪酬項＝加回版 DCF 目標價 − 標準 DCF 目標價（工作單 G12 第 3 條）；P/S 主腿不扣股票薪酬")
    vr("gap_time", "落差分解 2：時點（DCF 以 ke 推到目標時點；Comparable 以目標時點 TTM 營收）", "=0", "+0.00;-0.00", fe="兩法同為目標時點價，無時點落差；DCF 評價日價格另列於彙總表")
    vr("gap_lev", "落差分解 3：淨現金（DCF 於 EV 之上加淨現金並推到目標時點；P/S 主腿為股權口徑，不加淨現金）", "=-(cash_0-debt_0)/sh_val*(1+ke)^t_tgt", "+0.00;-0.00",
       fe=tf("DCF 加淨現金 ", ("cash_0-debt_0", "#,##0"), " 百萬美元（現金與短期投資 − 債務本金；Adobe 為淨債務，故 DCF 較低、本項為正）；P/S 主腿不加；＝−淨現金 ÷ 評價股數 ×（1＋ke）^t（工作單 G12 第 3 條）"))
    vr("gap_rer", "落差分解 4：相對倍數重估（由現行相對值回到歷史相對倍數係數；Comparable 主腿的重估貢獻）", f"=B{VR['tpcomp']}*(1-rel_ps_now/rel_mult)", "+0.00;-0.00",
       fe=tf("現行相對值 ", ("rel_ps_now", "0.00"), " 回到係數 ", ("rel_mult", "0.00"), "（P/S 讀數 ", ("rm_ps", "0.00"), "、前瞻 PSG 讀數 ", ("rm_psg_fwd", "0.00"), "）所隱含的重估＝Comparable 目標價 ×（1 − 現行 ÷ 係數）（工作單 G12 第 3 條，單獨點名）"))
    vr("gap_mult", "落差分解 5：殘差（成長與利潤率）＝落差 − 股票薪酬 − 時點 − 淨現金 − 相對倍數重估", f"=B{VR['gap']}-B{VR['gap_sbc']}-B{VR['gap_time']}-B{VR['gap_lev']}-B{VR['gap_rer']}", "+0.00;-0.00",
       fe="殘差：同業中位 P/S 隱含的成長與利潤率，與本模型以 WACC 折現的 FCFF 所隱含者之差（含 P/S 主腿用 TTM 營收、DCF 用現金流的口徑差）")
    vr("gap_chk", "核對：五項分解合計 − 落差（應為 0）", f"=B{VR['gap_sbc']}+B{VR['gap_time']}+B{VR['gap_lev']}+B{VR['gap_rer']}+B{VR['gap_mult']}-B{VR['gap']}", "0.000000")
    ps0w = "(" + "+".join(f"tp_w{s}*CF!C{CB[s]['ps0']}" for s in SC) + ")"
    vr("ab_ps0", "對照：DCF（股票薪酬加回）每股價值，評價日（US$；情境加權；不進加權目標價）", f"={ps0w}+B{VR['gap_sbc']}/(1+ke)^t_tgt", "0.00",
       fe=tf("費用化讀數 ", (f"{ps0w}", "0.00"), " ＋ 股票薪酬稅後現值（含終值）折到評價日 ", (f"B{VR['gap_sbc']}/(1+ke)^t_tgt", "0.00"), "；股數不變（不計入 SBC 對股數的稀釋）"))
    vr("ab_tp", "對照：DCF（股票薪酬加回）目標價（US$；情境加權；不進加權目標價）", f"=B{VR['tpdcf']}+B{VR['gap_sbc']}", "0.00",
       fe=tf("DCF 目標價 ", (f"B{VR['tpdcf']}", "0.00"), " ＋ 股票薪酬稅後現值 ", (f"B{VR['gap_sbc']}", "0.00"), "（工作單 G5.3：只作對照，加權目標價仍用費用化的 DCF）"))
    vr("ab_up", "對照：DCF（股票薪酬加回）目標價相對現價", f"=B{VR['ab_tp']}/px-1", "+0.0%;-0.0%",
       fe=tf("費用化 DCF 相對現價 ", (f"B{VR['updcf']}", "+0.0%;-0.0%"), "；加回後仍與 Comparable ", (f"B{VR['tpcomp']}", "0.00"), " 差 ", (f"B{VR['tpcomp']}-B{VR['ab_tp']}", "0.00"), " 美元"))
    vr("pe_hubs_now", "現價隱含 P/E：現價 ÷ 本模型 NTM 非 GAAP EPS（目標時點，情境 B）", f"=px/C{cmpr['ntm']}", "0.0", fe="本模型自有對照（無同業 P/E 資料）；NTM＝FY2027E 與 FY2028E 非 GAAP EPS 依 FY2027 結束日權重（Val 頁 Comparable 表）；EPS 以庫藏股法稀釋股數，DCF 以含全數 RSU 的評價股數")
    vr("san_dcf", "合理性關卡 1（G3.3）：DCF 目標價 ÷ 現價（<25% 或 >4 倍須診斷）", f"=B{VR['tpdcf']}/px", "0.00", f'=IF(OR(B{VR["san_dcf"]}<0.25,B{VR["san_dcf"]}>4),"觸發","通過")')
    vr("san_ev", "合理性關卡 2：企業價值（情境 B，US$M；為負須診斷）", f"=CF!C{CB['B']['ev']}", "#,##0", f'=IF(B{VR["san_ev"]}<=0,"觸發","通過")')
    vr("san_rec", "合理性關卡 3：估值評等（強力買進或強力放空須診斷）", f"=B{VR['rec_val']}", "@", f'=IF(OR(B{VR["san_rec"]}="強力放空",B{VR["san_rec"]}="強力買進"),"觸發","通過")')
    vr("san_g", "合理性關卡 4：FY2026 營收與非 GAAP 營業利益率對公司指引的最大差距（>10% 須診斷）", f"=MAX(ABS(PL!F{PB['B']['rev']}/g_rev26-1),ABS(PL!F{PB['B']['ngopm']}/g_ngopm26-1))", "0.0%", f'=IF(B{VR["san_g"]}>0.1,"觸發","通過")')
    vr("san_m27", "對照：FY2027 非 GAAP EPS（模型，情境 B）對賣方共識的差距（共識非指引，不入關卡）", f"=PL!G{PB['B']['ngeps']}/c_eps27-1", "+0.0%;-0.0%")
    vr("san_diag", "診斷結論", f'=IF(COUNTIF(C{VR["san_dcf"]}:C{VR["san_rec"]},"觸發")+IF(C{VR["san_g"]}="觸發",1,0)=0,"四項關卡皆通過：DCF 目標價為現價的 "&TEXT(B{VR["san_dcf"]},"0%")&"，EV 為正，評等 "&B{VR["rec_val"]}&"，FY2026 對指引最大差距 "&TEXT(B{VR["san_g"]},"0.0%")&"；股票薪酬加回的 DCF 目標價 US$"&TEXT(B{VR["ab_tp"]},"0")&"（相對現價 "&TEXT(B{VR["ab_up"]},"+0%;-0%")&"）只作對照；加權目標價距評等界線 "&TEXT(B{VR["bdist"]},"0")&" 個百分點","有關卡觸發：須先診斷輸入或口徑再發布（見 README.md 的 G3 診斷）")')
    # WACC 區
    f_(V, f"A{vw0}", "折現率與資本結構（個股 DCF 標準規格第 2 節）", bold=True)
    rows_w = [("rf", "無風險利率 rf", "=rf", "0.00%"), ("beta", "β（Blume 調整後兩來源平均）", "=beta", "0.000"), ("erp", "股權風險溢酬 ERP", "=erp", "0.00%"),
              ("ke", "股權成本 ke＝rf＋β × ERP", "=rf+beta*erp", "0.00%"), ("kd", "稅後債務成本＝稅前債務成本 ×（1 − 稅率）", "=kd_pre*(1-tax)", "0.00%"), ("tax", "稅率", "=tax", "0.0%"),
              ("mc", "股權市值（現價 × 評價股數，US$M）", f"=px*B{vw['sh_val']}", "#,##0"), ("wd", "債務權重 D÷(D＋E)", f"=debt_0/(debt_0+B{vw['mc']})", "0.00%"),
              ("wacc", "WACC（含敏感度調整）", f"=(1-B{vw['wd']})*B{vw['ke']}+B{vw['wd']}*B{vw['kd']}+wacc_adj", "0.00%"), ("g", "永續成長率 g", "=g_tv", "0.0%"),
              ("ronic", "永續期 RONIC＝WACC＋差", f"=B{vw['wacc']}+ronic_sp", "0.00%"),
              ("sh_basic", "評價股數：流通股（10-Q 封面，百萬股）", "=sh_basic", "0.000"),
              ("rsu", "評價股數：RSU 與 PSU（扣預期沒收）", "=rsu_dil*(1-forfeit)", "0.000"),
              ("opt", "評價股數：選擇權庫藏股法淨增股數", "=opt_dil", "0.000"),
              ("sh_val", "評價股數合計（百萬股）", f"=B{vw['sh_basic']}+B{vw['rsu']}+B{vw['opt']}", "0.000")]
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
    f_(V, f"A{c0}", "Comparable 主腿（情境 A／B／C；同業中位 P/S × 相對倍數係數 × 目標時點 TTM 營收 ÷ 基本流通股數）；最後四列為本模型 EPS 對照（不進加權目標價）", bold=True)
    for j, h in enumerate(["項目", "情境 A", "情境 B", "情境 C"], 1):
        f_(V, f"{L_(j)}{c0 + 1}", h, bold=True, fill=HDR)
    clab0 = {"rev26": ("FY2026A 營收（US$M）", "#,##0.0"), "rev27": ("FY2027E 營收（US$M）", "#,##0.0"), "wt": ("FY2026 權重＝(FY2026 結束日 − (目標時點 − 365 天)) ÷ 365", "0.000"),
             "ttm": ("目標時點 TTM 營收（US$M；日期加權；FY2027 扣第 53 週，因任何 365 天窗口只含約 52 週）", "#,##0.0"), "ps": ("採用 P/S（同業中位 P/S × 相對倍數係數）", "0.00"), "shs": ("基本流通股數（百萬股；同業與歷史 P/S 的市值都用基本股數，故不用稀釋股數）", "0.000"),
             "cmpps": ("主腿每股價值（目標時點，US$）", "0.00")}
    clab = {"eps27": ("FY2027E 非 GAAP EPS（US$）", "0.00"), "eps28": ("FY2028E 非 GAAP EPS（US$）", "0.00"),
            "w27": ("FY2027 權重＝(FY2027 結束日 − 目標時點) ÷ 365；FY2027 結束日＝FY2026 結束日 ＋ 371 天（2027-12-03，52／53 週年）", "0.000"), "ntm": ("目標時點 NTM 非 GAAP EPS（US$）", "0.00"),
            }
    clab.update(clab0)
    for i, k in enumerate(cmp_keys):
        f_(V, f"A{cmpr[k]}", clab[k][0])
    for k, r_ in cmpr.items():
        VR["c_" + k] = r_
    for c, s in zip("BCD", SC):
        f_(V, f"{c}{cmpr['eps27']}", f"=PL!G{PB[s]['ngeps']}", "0.00")
        f_(V, f"{c}{cmpr['eps28']}", f"=PL!H{PB[s]['ngeps']}", "0.00")
        f_(V, f"{c}{cmpr['w27']}", "=MAX(0,fy_end+371-tp_date)/365", "0.000")
        f_(V, f"{c}{cmpr['ntm']}", f"={c}{cmpr['w27']}*{c}{cmpr['eps27']}+(1-{c}{cmpr['w27']})*{c}{cmpr['eps28']}", "0.00")
        f_(V, f"{c}{cmpr['rev26']}", f"=PL!F{PB[s]['rev']}", "#,##0.0")
        f_(V, f"{c}{cmpr['rev27']}", f"=PL!G{PB[s]['rev']}", "#,##0.0")
        f_(V, f"{c}{cmpr['wt']}", "=MAX(0,fy_end-(tp_date-365))/365", "0.000")
        f_(V, f"{c}{cmpr['ttm']}", f"={c}{cmpr['wt']}*{c}{cmpr['rev26']}+(1-{c}{cmpr['wt']})*({c}{cmpr['rev27']}-wk_extra)", "#,##0.0")
        f_(V, f"{c}{cmpr['ps']}", "=ps_peer*rel_mult", "0.00")
        f_(V, f"{c}{cmpr['shs']}", "=sh_basic", "0.000")   # v0.4（G1）：P/S 的市值＝收盤 × 基本流通股，換回每股也除基本流通股；DCF 仍用稀釋股數
        f_(V, f"{c}{cmpr['cmpps']}", f"={c}{cmpr['ps']}*{c}{cmpr['ttm']}/{c}{cmpr['shs']}", "0.00")
    # 同業表
    f_(V, f"A{p0}", f"同業 P/S（價格日 {HI.PPD}；市值＝收盤×股數÷最新 TTM 營收；共用同業現價檔 {HI.PPF}；皆為美國 GAAP 申報人）", bold=True)
    for j, h in enumerate(["同業", "P/S（倍）", "價格日", "備註"], 1):
        f_(V, f"{L_(j)}{p0 + 1}", h, bold=True, fill=HDR)
    import csv as _csv
    prow = list(_csv.DictReader(open(os.path.join(HERE, "..", "data", "relmult_hist", "peer_ps.d", HI.PXD, "adobe.csv"), encoding="utf-8-sig")))
    peers = [r_ for r_ in prow if r_["代號"] != "ADBE"]
    for i, r_ in enumerate(peers):
        f_(V, f"A{VR['peer0'] + i}", r_["代號"])
        f_(V, f"B{VR['peer0'] + i}", float(r_["P/S"]), "0.00", blue=True)
        f_(V, f"C{VR['peer0'] + i}", r_["價格日"])
        f_(V, f"D{VR['peer0'] + i}", "TTM 營收季末 " + r_["TTM 營收季末"])
    VR["peer_med"] = VR["peer0"] + len(peers)
    VR["peer_n"] = len(peers)
    own = next(r_ for r_ in prow if r_["代號"] == "ADBE")
    f_(V, f"A{VR['peer_med']}", f"中位數（{len(peers)} 家）")
    f_(V, f"B{VR['peer_med']}", f"=MEDIAN(B{VR['peer0']}:B{VR['peer_med'] - 1})", "0.00")
    f_(V, f"C{VR['peer_med']}", f'=IF(ABS(B{VR["peer_med"]}-ps_peer)<0.005,"與 In 頁 ps_peer 一致","與 In 頁 ps_peer 不一致")')
    f_(V, f"A{VR['peer_med'] + 1}", f"ADBE 現行 P/S（價格日 {HI.PPD}）")
    f_(V, f"B{VR['peer_med'] + 1}", "=px*sh_basic/h_rev_ltm", "0.00")
    VR["peer_hubs"] = VR["peer_med"] + 1
    # 方法對照（v0.4）：換一種讀法時的係數、Comparable、加權目標價、評等；全部公式，不進目標價
    a0 = VR["peer_hubs"] + 3
    VR["alt_hdr"] = a0
    f_(V, f"A{a0}", "方法對照：同業法換一種讀法，目標價與評等怎麼變（只作對照，不進加權目標價）", bold=True)
    for j, h in enumerate(["讀法", "係數", "Comparable（US$）", "加權（US$）", "對現價與評等"], 1):
        f_(V, f"{L_(j)}{a0 + 1}", h, bold=True, fill=HDR)
    _cmp = f"$B${VR['tpcomp']}"
    _she = f"(PL!G{PB['B']['she']}/PL!F{PB['B']['she']})"
    alts = [("base", "方法對照：本版採用（兩讀數幾何平均，夾在歷史範圍）", "=rel_mult", f"={_cmp}"),
            ("raw", "方法對照：不夾在歷史範圍", "=rel_mult_raw", f"={_cmp}*rel_mult_raw/rel_mult"),
            ("ttmpeer", "方法對照：v0.3 的混用（ADBE 未來一年對同業過去 12 個月，不夾）", "=SQRT(rm_ps*rm_psg_med*co_g_fwd/peer_g_ttm)", f"={_cmp}*SQRT(rm_ps*rm_psg_med*co_g_fwd/peer_g_ttm)/rel_mult"),
            ("ps", "方法對照：只用股價營收比歷史讀數（不看成長差）", "=rm_ps", f"={_cmp}*rm_ps/rel_mult"),
            ("ttm", "方法對照：兩邊都用過去 12 個月成長", "=SQRT(rm_ps*rm_psg)", f"={_cmp}*SQRT(rm_ps*rm_psg)/rel_mult"),
            ("one", "方法對照：係數設 1（與同業同倍數）", "=1", f"={_cmp}/rel_mult"),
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
    f_(V, f"A{r_}", "成長比是否適用：ADBE／同業中位未來一年營收年增（任一方低於 2% 時應只用 P/S 讀數）")
    f_(V, f"B{r_}", "=co_g_fwd", "0.0%")
    f_(V, f"C{r_}", "=peer_g", "0.0%")
    f_(V, f"E{r_}", '=IF(MIN(co_g_fwd,peer_g)<0.02,"不適用：依規則改用只用 P/S 讀數的列；係數因此由低跳高，這是規則的斷點，不可據此升評","適用：兩邊都不低於 2%；ADBE 若再放慢、跌破 2%，規則會改成只用 P/S 讀數（上方那一列），成長變差目標價反而跳高，這是規則的斷點，不可據此升評")')
    # 保守情境的終值成長對照：FY2032 營收在縮，終值卻假設每年成長 g_tv
    XC = lambda k: f"CF!$C${CB['C'][k]}"
    for i, g_ in enumerate((0.0, -0.01)):
        r_ = VR["alt_chk"] + 1 + i
        VR[f"alt_ctv{i}"] = r_
        f_(V, f"A{r_}", f"保守情境（C）DCF 每股價值（目標時點，US$）：終值成長改為每年 {g_:.0%}（B 欄；衰退時不假設收回投入資本）對照基準終值成長（D 欄）")
        f_(V, f"B{r_}", f"=({XC('spv')}+CF!$L${CB['C']['nopat']}*(1+({g_}))*(1-MAX(0,{g_})/ronic)/(wacc-({g_}))*{XC('tvdf')}+{XC('nc')})/{XC('shv')}*(1+ke)^t_tgt", "0.00")
        f_(V, f"D{r_}", f"={XC('ps1')}", "0.00")
        f_(V, f"E{r_}", f'="保守情境 FY2032 營收年增 "&TEXT(PL!L{PB["C"]["g"]},"0.0%")&"；只作對照，不進目標價"')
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
    inhash = hashlib.sha256(json.dumps([[str(x) for x in it] for it in INP] + [sorted((k, str(v)) for k, v in ov.items())] + [VERSION, hashlib.sha256(open(os.path.abspath(__file__), "rb").read() + open(os.path.join(HERE, "ad_inputs.py"), "rb").read()).hexdigest()], ensure_ascii=False).encode()).hexdigest()[:10]
    build_id = f"adobe-{VERSION}-{inhash}"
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
    f_(RV, "A2", "讀法：以情境 B 路徑反解「情境 B 的 DCF 每股價值推到目標時點＝現價」（與目標價同一時點口徑：評價日每股價值 ×（1＋股權成本）^年數）。營業利益率與營收規模兩項只動 FY2028 起的營業利益（FY2026 Q4 與 FY2027 為錨點；折舊、資本支出、營運資金不變）；現價低於模型值時，「現價隱含」是把模型往下調到現價所需的幅度。")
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
    kv("oth", "淨現金（US$M）", "=cash_0-debt_0", "#,##0.0")
    kv("evr", "支持現價所需的企業價值 EV（US$M）", f"=B{A['v0']}*B{A['sh']}-B{A['oth']}", "#,##0.0")
    kv("ev", "模型企業價值 EV（情境 B）", f"=CF!C{CBB['ev']}", "#,##0.0")
    kv("evx", "現價所需 EV 為模型的倍數", f"=B{A['evr']}/B{A['ev']}", "0.00")
    kv("v_b", "模型：情境 B 評價日每股價值（美元）", f"=(B{A['ev']}+B{A['oth']})/B{A['sh']}", "0.00")
    r += 1
    yh = r
    for j, h in enumerate(["項目（情境 B）", "Q4 2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"], 1):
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
    yr("rev", "營收（US$M；Q4 為單季實績）", lambda vc, c: f"=CF!{vc}{CBB['rev']}" if vc != "F" else f"=Q4E!B{Q4['rev']}", "#,##0.0")
    yr("ebit", "營業利益 EBIT（US$M；財報口徑）", lambda vc, c: f"=CF!{vc}{CBB['ebit']}", "#,##0.0")
    yr("m", "營業利益率", lambda vc, c: f"={c}{Y['ebit']}/{c}{Y['rev']}", "0.0%")
    yr("df", "折現因子", lambda vc, c: f"=CF!{vc}{CBB['df']}", "0.0000")
    yr("tvf", "終值係數（只在 FY2032：(1＋g)(1 − g ÷ RONIC) ÷ (WACC − g) ×終值折現因子；tv_alt＝1 時 (1＋g) ÷ (WACC − g)）",
       lambda vc, c: ("=IF(tv_alt=1,(1+g_tv)/(wacc-g_tv),(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv))*CF!C" + str(CBB["tvdf"])) if vc == "L" else "=0", "0.0000")
    yr("k", "每 1 美元營業利益對 EV 的貢獻（Q4 2026 與 FY2027 為錨點不動，記 0）", lambda vc, c: "=0" if vc in ("F", "G") else f"=(1-tax)*({c}{Y['df']}+{c}{Y['tvf']})", "0.0000")
    r += 1
    f_(RV, f"A{r}", "(a) 現價隱含的預測期營業利益率（FY2028–FY2032 統一一個營業利益率；營收、折舊、資本支出、營運資金不變）", bold=True)
    r += 1
    kv("S", "營收 × 貢獻係數合計（US$M）", f"=SUMPRODUCT(B{Y['rev']}:H{Y['rev']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("E0", "與 FY2028 起營業利益無關的 EV（US$M）", f"=B{A['ev']}-SUMPRODUCT(B{Y['ebit']}:H{Y['ebit']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("m0", "模型：基準的等效營業利益率（FY2028–FY2032，以同一係數加權）", f"=(B{A['ev']}-B{A['E0']})/B{A['S']}", "0.0%", "終值年（FY2032）權重大")
    kv("m1", "現價隱含的營業利益率（GAAP，SBC 費用化）", f"=(B{A['evr']}-B{A['E0']})/B{A['S']}", "0.0%")
    kv("m_chk", "判讀", f'=IF(B{A["m1"]}>1,"超過 100%：單靠營業利益率無法支持現價",IF(B{A["m1"]}<0,"低於 0：現價低於任何正營業利益率的價值",IF(B{A["m1"]}>MAX(D{Y["m"]}:H{Y["m"]}),"高於模型預測期任一年","在模型預測期範圍內")))', "@")
    r += 1
    f_(RV, f"A{r}", "(b) 現價隱含的營收規模（FY2028–FY2032 營收與營業利益等比例調整；營業利益率不變，折舊、資本支出、營運資金不變）", bold=True)
    r += 1
    kv("EB", "FY2028–FY2032 營業利益 × 貢獻係數合計（US$M；調整一倍所改變的 EV）", f"=SUMPRODUCT(B{Y['ebit']}:H{Y['ebit']},B{Y['k']}:H{Y['k']})", "#,##0.0")
    kv("s1", "現價隱含的營收倍數（模型＝1）", f"=1+(B{A['evr']}-B{A['ev']})/B{A['EB']}", "0.00")
    kv("rv1", "現價隱含的 FY2028 營收（US$M）", f"=B{A['s1']}*D{Y['rev']}", "#,##0.0")
    kv("rv0", "模型：FY2028 營收（情境 B；US$M）", f"=D{Y['rev']}", "#,##0.0")
    kv("g1", "現價隱含的 FY2028 營收年增率", f"=B{A['rv1']}/C{Y['rev']}-1", "0.0%")
    kv("g0", "模型：FY2028 營收年增率（情境 B）", f"=D{Y['rev']}/C{Y['rev']}-1", "0.0%")
    r += 1
    f_(RV, f"A{r}", "(c) 現價隱含的 WACC（各年現金流不變；永續期 RONIC＝WACC＋超額報酬差；二分法 40 次）", bold=True)
    r += 1
    for j, h in enumerate(["次", "下界", "上界", "中點", "中點的評價日每股價值（美元）"], 1):
        f_(RV, f"{L_(j)}{r}", h, bold=True, fill=HDR)
    r += 1
    cfr, tr, nor, ffr = CBB["cf"], CBB["t"], CBB["nopat"], CBB["fcff"]
    tvdf_t = f"(fy_end-val_date)/365+6"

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
    f_(RV, f"A{r}", "B. Comparable（同業中位 P/S）：支持現價所需的倍數", bold=True)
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
                      "）；或 FY2028–FY2032 營收與營業利益為模型的 ", (f"B{A['s1']}", "0.00"), " 倍（FY2028 營收 ", (f"B{A['rv1']}", "#,##0"), " 百萬美元，模型 ", (f"B{A['rv0']}", "#,##0"),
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
    sec("1. 公司指引對帳（Q4 與 FY2026 為實績對 2026-09-10 指引；FY2027 為模型對 2026-12-09 指引；只作對照）", ["項目", "模型（情境 B）或實績", "指引或共識", "差距（相對對照）", "說明"])
    for key, lab, fm, ref, nf, note in [
        ("q4rev", "Q4 FY2026 營收（US$M）：實績 vs Q3 時的指引中點", f"=Q4E!B{q['rev']}", "=g_rev_q4", "#,##0.0", "指引 6,800–6,850；實績 6,866（8-K）"),
        ("q4ngopm", "Q4 FY2026 非 GAAP 營業利益率：實績 vs 指引", f"=Q4E!B{q['ngop']}/Q4E!B{q['rev']}", "=g_ngopm_q4", "0.0%", "指引約 44%；實績 3,046 ÷ 6,866"),
        ("fy26rev", "FY2026 營收（US$M）：實績 vs 指引", f"=PL!F{PBB['rev']}", "=g_rev26", "#,##0.0", "指引 26,576–26,626；實績 26,642"),
        ("fy26ngopm", "FY2026 非 GAAP 營業利益率：實績 vs 指引", f"=PL!F{PBB['ngopm']}", "=g_ngopm26", "0.0%", "指引約 45%"),
        ("fy26eps", "FY2026 非 GAAP EPS（US$）：實績 vs 指引", f"=PL!F{PBB['ngeps']}", "=g_eps26", "0.00", "指引 24.45–24.50；實績 24.52（新聞稿全年欄；每股數字不按季相加）"),
        ("fy27g", "FY2027 營收（US$M）：模型 vs 2026-12-09 指引中點", f"=PL!G{PBB['rev']}", "=g_rev27", "#,##0.0", "指引 27,900–28,100，含第 53 週約 520；模型席位與取代假設依 Q4 實績與新指引重設（In 頁 C 節），未直接對齊指引"),
        ("fy27gm", "FY2027 非 GAAP 營業利益率：模型 vs 指引", f"=PL!G{PBB['ngopm']}", "=g_ngopm27", "0.0%", "指引約 45%；模型以 FY2026 對 FY2025 增量利益率延伸"),
        ("fy27ge", "FY2027 非 GAAP EPS（US$）：模型 vs 指引中點", f"=PL!G{PBB['ngeps']}", "=g_eps27", "0.00", "指引 28.00–28.20、稀釋股數約 365；模型股數依回購推算"),
        ("fy27ai", "FY2027 AI-first 營收（US$M）：模型 vs 公司目標", f"=Thesis!G{TB['B']['aiRev']}", "=g_ai27", "#,##0.0", "公司目標「超過 850」（法說，第二來源轉述）"),
        ("fy26c", "FY2026 營收（US$M）：模型 vs 賣方共識", f"=PL!F{PBB['rev']}", "=c_rev26", "#,##0.0", "StockAnalysis（S&P Global）39 位，Q3 後；FY2026 已為實績"),
        ("fy27c", "FY2027 營收（US$M）：模型 vs 賣方共識", f"=PL!G{PBB['rev']}", "=c_rev27", "#,##0.0", "StockAnalysis 摘要框（2026-10-13，Q4 財報前，已過期）；共識明細表鎖住"),
        ("fy27e", "FY2027 非 GAAP EPS（US$）：模型 vs 賣方共識", f"=PL!G{PBB['ngeps']}", "=c_eps27", "0.00", "共識口徑為公司非 GAAP（Q4 財報前，已過期）；模型以自有稅率與股數"),
        ("tpc", "目標價（US$）：模型加權 vs 賣方平均", f"=Val!B{VR['tp']}", "=c_tp", "0.00", "StockAnalysis 39 位（2026-10-13，Q4 財報前，已過期）；只作對照")]:
        f_(RC, f"A{r}", lab)
        f_(RC, f"B{r}", fm, nf)
        f_(RC, f"C{r}", ref, nf)
        f_(RC, f"D{r}", f"=B{r}/C{r}-1", "+0.0%;-0.0%")
        if nf == "0.0%":    # 比率列：差距以個百分點計（B − C），括號附相對差距 %
            f_(RC, f"E{r}", tf(("IF(B" + str(r) + ">C" + str(r) + ",\"高於\",\"低於\")", "@"), "對照 ", (f"ABS(B{r}-C{r})*100", "0.00"), " 個百分點（相對差距 ", (f"ABS(D{r})", "0.0%"), "）；", note))
        else:               # 金額與每股列：相對差距以 % 計
            f_(RC, f"E{r}", tf(("IF(D" + str(r) + ">0,\"高於\",\"低於\")", "@"), "對照 ", (f"ABS(D{r})", "0.0%"), "；", note))
        A[key] = r
        r += 1
    r += 1
    sec("2. Q4 實績對前次指引與 FY2027 指引的拆解", ["項目", "數值", "說明"])
    row("q4gap", "Q4 營收：實績 − Q3 時的指引中點（US$M）", [f"=Q4E!B{q['rev']}-g_rev_q4"], ["+#,##0.0;-#,##0.0"], "實績高於指引中點；但年底 ARR 年增 9.5%（公司口徑）低於目標 10.2%（營收好、領先指標差）")
    row("q4_implied", "Q3 時指引中點隱含的 Q4 營收年增", [f"=g_rev_q4/h_rev_q425-1"], ["0.0%"], "實績見下一列")
    row("q4_pct", "Q4 營收年增（實績）", [f"=Q4E!B{q['rev']}/h_rev_q425-1"], ["+0.0%;-0.0%"], "")
    row("m27", "FY2027 非 GAAP 營業利益率：模型（情境 B）vs FY2027 指引約 45%", [f"=PL!G{PBB['ngopm']}", "=g_ngopm27"], ["0.0%", "0.0%"], "FY2027 指引（2026-12-09）屬 Interested-party，只作對照；模型以 FY2026 對 FY2025 的增量利益率延伸，不採用管理層說法")
    r += 1
    sec("3. 反解：支持現價所需的主導變數（整本重算；快照）", ["項目", "數值", "說明"])
    kr = kreq or {}
    row("k_key", "主導變數：相對倍數係數（Comparable 單一最大槓桿；基準＝P/S 歷史讀數與前瞻 PSG 讀數幾何平均，Derived）", [kr.get("base", None)], ["0.000"], "加權目標價一半來自 Comparable；建置時整本重算快照")
    row("k_req", "反解值：使加權目標價＝現價所需的相對倍數係數", [kr.get("required", None)], ["0.000"], "割線法，LibreOffice 整本重算；對照歷史相對倍數的 PSG 單讀數與歷史低值（In 頁）")
    row("k_m", "反解值對應的採用 P/S（同業中位 P/S × 反解係數）", [f"=B{r - 1}*ps_peer"], ["0.00"], "對照 ADBE 現行 P/S（Val 頁同業表）")
    row("k_tp", "核對：反解值代入後的加權目標價（US$）", [kr.get("tp", None)], ["0.00"], "應≈現價")
    row("k_dn", "評等界線 −25%（中立／放空）：加權目標價上檔空間落在 −25% 所需的相對倍數係數", [kr.get("flip_m25", None)], ["0.000"], "整本重算快照；對照歷史讀數區間（低／高見 In 頁）")
    row("k_up", "評等界線 +25%（買進／中立）：加權目標價上檔空間落在 +25% 所需的相對倍數係數", [kr.get("flip_p25", None)], ["0.000"], "整本重算快照；係數低於此值則評等降為中立；對照歷史讀數區間（低／高見 In 頁）")
    row("k_im", "次要反解（DCF 側）：使加權目標價＝現價所需的增量非 GAAP 營業利益率", [kr.get("inc_required", None), kr.get("inc_base", None)], ["0.0%", "0.0%"], "B＝反解值；C＝基準；單靠增量利益率需降到負值才能使加權目標價＝現價（DCF 只占一半），故不是主導變數")
    r += 1
    sec("4. 資料日期核對（相對股價基準日；超過 2 個交易日標逾期；工作單 G2.10）", ["項目", "資料日", "與股價基準日相差（交易日）", "狀態"])
    for key, lab, dn in [("d_rf", "無風險利率", "rf_date"), ("d_ps", "同業 P/S（主腿；最舊同業資料日）", "ps_peer_date"), ("d_cons", "賣方共識", "c_date"), ("d_px", "現價", "px_date")]:
        f_(RC, f"A{r}", lab)
        f_(RC, f"B{r}", f"={dn}", "yyyy-mm-dd")
        f_(RC, f"C{r}", f"=NETWORKDAYS(MIN(B{r},px_date),MAX(B{r},px_date))-1", "0")
        f_(RC, f"D{r}", f'=IF(C{r}>2,"逾期","未逾期")')
        A[key] = r
        r += 1
    f_(RC, f"A{r}", "β（Yahoo Finance 無日期；Fox Business 2026-11-27，早於現價日 3 個交易日，本版未換）兩來源日期未對齊，標未核；Blume 調整後平均進模型。")
    r += 1
    f_(RC, f"A{r}", tf("同業中位 P/S ", ("ps_peer", "0.00"), f" 為 {HI.PP_MED_NAME}（資料日 ", ("ps_peer_date", "yyyy-mm-dd"), "，距現價日 ", (f"C{A['d_ps']}", "0"), f" 個工作日，逾期 {HI.PP['n_stale']} 家）：其餘同業不動時，{HI.PP_MED_NAME} 降到 {HI.PP_LO_NAME} 的 {HI.PP_LO:.2f} 以下則中位降至 {HI.PP_LO:.2f}（{HI.PP_LO/HI.PP['peer_median_ps']-1:+.1%}，下修上限）；升到 {HI.PP_HI_NAME} 的 {HI.PP_HI:.2f} 以上則中位升至 {HI.PP_HI:.2f}（{HI.PP_HI/HI.PP['peer_median_ps']-1:+.1%}）。ADSK、CRM、DOCU 的近四季營收與股數已滾入 2026 年 10 月季度（SEC 申報）。"))
    r += 2
    sec("5. 同業可比性（工作單 G2.6；倍數分母期間、會計準則、租賃處理）", ["同業", "P/S（倍）", "會計準則／租賃處理", "備註"])
    A["peer0"] = r
    _pn = {"ADSK": "美國 GAAP；會計年度 1 月；2026-11-24 公布新季，TTM 已更新", "INTU": "美國 GAAP；會計年度 7 月；2026-11 公布新季，TTM 以頁面值為準", "CRM": "美國 GAAP；會計年度 1 月；2026-12-02 盤後公布新季，TTM 已更新",
           "NOW": "美國 GAAP；曆年", "WDAY": "美國 GAAP；會計年度 1 月；2026-11-24 公布新季，TTM 已更新", "TEAM": "美國 GAAP；會計年度 6 月", "DOCU": "美國 GAAP；會計年度 1 月；2026-12-03 公布新季，TTM 已更新"}
    for i_, (n_, note_) in enumerate([(k_, _pn[k_]) for k_ in HI.PP["peers"]]):
        f_(RC, f"A{r}", n_)
        f_(RC, f"B{r}", f"=INDEX(Val!B{VR['peer0']}:B{VR['peer0'] + 6},MATCH(\"{n_}\",Val!A{VR['peer0']}:A{VR['peer0'] + 6},0))", "0.00")
        f_(RC, f"C{r}", "美國 GAAP；營業租賃入資產負債表，P/S 不受影響")
        f_(RC, f"D{r}", note_)
        r += 1
    A["peer_end"] = r - 1
    row("ps_med", f"同業中位 P/S（主腿；價格日 {HI.PPD}）", ["=ps_peer", "=ps_peer_db"], ["0.00", "0.00"], f"B＝現價日中位（{HI.PP_N} 家，逾期 {HI.PP['n_stale']} 家，見第 4 節）；C＝資料庫最近一季中位（{HI.PP['db_last_quarter']['q']}，僅 {HI.PP['db_last_quarter']['n_peers']} 家，Sens 對照案）；市值÷TTM 營收")
    row("ps_rel", "ADBE 現行 P/S 相對值（現價日）／模型相對倍數係數", ["=rel_ps_now", "=rel_mult"], ["0.00", "0.00"], "係數＝P/S 歷史讀數與前瞻 PSG 讀數的幾何平均，夾在近 20 季範圍（v0.4 起成長比兩邊都用未來一年；兩邊都用過去 12 個月為 1.098）；係數與現行相對值的差代表重估")
    r += 1
    sec("6. AI 淨效果（情境 A／B／C，FY2032E，US$M）", ["項目", "情境 A", "情境 B", "情境 C"])
    for k, lab, key, nf in [("ai_rev", "AI 增量：AI-first 營收", "aiRev", "#,##0.0"), ("ai_loss", "AI 侵蝕：席位被取代的營收損失", "loss", "#,##0.0"), ("ai_inc", "增量推論成本", "inc", "#,##0.0"),
                            ("ai_net", "AI 淨效果", "net", "#,##0.0"), ("ai_brk", "損益兩平每請求單價（US$）", "brk", "0.0000"), ("ai_price", "模型每請求單價（US$）", "price", "0.0000"),
                            ("ai_share", "推論成本占非 GAAP 營業成本", "share", "0.0%")]:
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
    import facts_adobe as FH
    A["nf0"] = r
    for t in FH.NOT_FOUND:
        f_(RC, f"A{r}", t)
        f_(RC, f"B{r}", "未找到")
        r += 1
    A["nf1"] = r - 1
    RC.column_dimensions["A"].width = 80
    RC.column_dimensions["E"].width = 60
    return A


def readme(wb, RD, build_id, VR, RVA, RCA, vw, SENS):
    TBB, PBB = TB["B"], PB["B"]
    f_(RD, "A1", tf(f"Adobe（ADBE）個股模型 {VERSION}｜build_id {build_id}｜資料截止日 ", ("data_date", "yyyy-mm-dd"), f"｜成品日 {BUILD_DATE}｜股價基準日 ", ("px_date", "yyyy-mm-dd"), "｜評價日 ", ("val_date", "yyyy-mm-dd"), "｜本版未做先驗"))
    f_(RD, "A2", tf(f"本版要點（{VERSION}；同業法口徑修正，營運假設不變）：（1）成長比兩邊都改用未來一年：ADBE ", ("co_g_fwd", "0.0%"), " 對同業中位 ", ("peer_g", "0.0%"), "；v0.3 的分母是同業過去 12 個月的 ", ("peer_g_ttm", "0.0%"), "，同業也在減速，等於把 ADBE 的倍數多打了一次折。"
                    "（2）係數夾在近 20 季相對股價營收比的 ", ("rm_min", "0.00"), "–", ("rm_max", "0.00"), "：未夾為 ", ("rel_mult_raw", "0.000"), "，採用 ", ("rel_mult", "0.000"), "。"
                    "（3）同業法改除基本流通股 ", ("sh_basic", "0.0"), " 百萬股（同業與歷史市值都用基本股數）。（4）同業三家（ADSK、CRM、DOCU）滾入 2026 年 10 月季度，中位 P/S ", ("ps_peer", "0.00"), "。"
                    "加權目標價 US$", (f"Val!B{VR['tp']}", "0.00"), "（v0.3 為 205.66），上檔空間 ", (f"Val!B{VR['up']}", "+0.0%;-0.0%"), "，評等 ", (f"Val!B{VR['rec']}", "@"), "（v0.3 為中立）。逐項影響見 README.md。"))
    f_(RD, "A3", tf("命題：AI 進入設計與生產力軟體後，Adobe 的價值被重新分配：生成式工具取代創意席位是侵蝕，Firefly 生成點數與 AI 加值方案（AI-first 營收）是增量，推論成本是代價。情境 B 下 FY2032 AI 淨效果 US$M ", (f"Thesis!L{TB['B']['net']}", "#,##0"),
                    "（AI-first 營收 ", (f"Thesis!L{TB['B']['aiRev']}", "#,##0"), " − 席位取代損失 ", (f"Thesis!L{TB['B']['loss']}", "#,##0"), " − 增量推論成本 ", (f"Thesis!L{TB['B']['inc']}", "#,##0"), "）。"))
    f_(RD, "A4", tf("核心問題：FY2032 的 AI 淨效果在情境 A／B／C 各為 US$M ", (f"Thesis!L{TB['A']['net']}", "#,##0"), "／", (f"Thesis!L{TB['B']['net']}", "#,##0"), "／", (f"Thesis!L{TB['C']['net']}", "#,##0"),
                    "；FY2032 營收情境 B 為 US$M ", (f"PL!L{PBB['rev']}", "#,##0"), "。每請求推論成本為單價的 ", ("Thesis!D9", "0.0%"), "（Analogy，Adobe 未揭露）；承重的是席位取代率、AI-first 成長與增量利益率。"))
    f_(RD, "A5", tf("投資建議：", (f"Val!B{VR['rec']}", "@"), "——在『兩客群席位與單價依情境路徑、生成式工具取代席位的侵蝕依情境、AI-first 營收依 ARR 路徑、非 GAAP 營業利益依增量利益率、股票薪酬依規格費用化（不加回）』的基準假設下；加權目標價 US$",
                    (f"Val!B{VR['tp']}", "0.00"), "（DCF ", (f"Val!B{VR['tpdcf']}", "0.00"), "、Comparable ", (f"Val!B{VR['tpcomp']}", "0.00"), "），上檔空間 ", (f"Val!B{VR['up']}", "+0.0%;-0.0%"),
                    "（現價 US$", ("px", "0.00"), "，", ("px_date", "yyyy-mm-dd"), "）。"))
    f_(RD, "A6", tf("重點觀察 1：DCF 與 Comparable 差 US$", (f"ABS(Val!B{VR['gap']})", "0.00"), "；落差分解（每股）：股票薪酬 ", (f"Val!B{VR['gap_sbc']}", "+0.00;-0.00"), "、淨現金 ", (f"Val!B{VR['gap_lev']}", "+0.00;-0.00"), "、相對倍數重估 ", (f"Val!B{VR['gap_rer']}", "+0.00;-0.00"), "、殘差 ", (f"Val!B{VR['gap_mult']}", "+0.00;-0.00"), "。ADBE 現行 P/S 為同業中位數的 ",
                    (f"Val!B{VR['perel']}", "0.00"), " 倍；相對倍數係數基準 ", ("rel_mult", "0.00"), "（P/S 歷史讀數 ", ("rm_ps", "0.00"), " 與前瞻 PSG 讀數 ", ("rm_psg_fwd", "0.00"), " 的幾何平均；前瞻 PSG＝PSG 歷史中位數 ", ("rm_psg_med", "0.00"), " × FY2027 營收年增 ", ("co_g_fwd", "0.0%"), " ÷ 同業未來一年年增 ", ("peer_g", "0.0%"), "；兩讀數相差大，只用 P/S 讀數時加權 ", (f"Val!D{VR['alt_ps']}", "0"), " 美元、", (f"Val!E{VR['alt_ps']}", "@"), "）。"))
    f_(RD, "A7", tf("重點觀察 2：距評等界線 ", (f"Val!B{VR['bdist']}", "0.0"), " 個百分點（最近界線 ", (f"Val!C{VR['bdist']}", "@"), "）；", (f"Val!E{VR['bdist']}", "@"), "。"))
    f_(RD, "A8", tf("重點觀察 3：收支關卡（FY2026–FY2030 自由現金流減股利，情境 B）US$M ", (f"Val!B{VR['gatev']}", "#,##0"), "，", (f"IF(Val!B{VR['gatev']}<0,\"未通過\",\"通過\")", "@"),
                    "；DCF 終值占 EV（情境 B）", (f"Val!C{VR['tvsh2']}", "0%"), "；現價要成立，FY2028 起現金流須為模型基準的 ", (f"RevDCF!B{RVA['evx']}", "0.0"), " 倍。"))
    f_(RD, "A9", tf("指引對照：Q4 FY2026 營收實績 US$M ", (f"Recon!B{RCA['q4rev']}", "#,##0"), " 對 Q3 時的指引中點 ", (f"Recon!C{RCA['q4rev']}", "#,##0"), "（", (f"Recon!D{RCA['q4rev']}", "+0.0%;-0.0%"), "）；FY2027 營收模型（情境 B）US$M ", (f"Recon!B{RCA['fy27g']}", "#,##0"), " 對指引中點 ", (f"Recon!C{RCA['fy27g']}", "#,##0"), "（", (f"Recon!D{RCA['fy27g']}", "+0.0%;-0.0%"), "）；"
                    "FY2027 非 GAAP 營業利益率模型 ", (f"Recon!B{RCA['m27']}", "0.0%"), " 對指引約 ", (f"Recon!C{RCA['m27']}", "0.0%"), "（指引只在 Recon 對照，不作基準）。"))
    f_(RD, "A10", "驅動 → 推導對照表（每頁輸入、推導量、因果方向）", bold=True)
    for j, h in enumerate(["頁", "輸入（In 頁鍵）", "推導量", "因果方向"], 1):
        f_(RD, f"{L_(j)}11", h, bold=True)
    mp = [("Thesis", "wk_extra、sg_c27／sg_c32、sg_b27／sg_b32、pg_c、pg_b、sem_arr", "兩客群核心訂閱營收", "席位淨成長與單價年增上升 → 營收上升"),
          ("Thesis", "exp_c、exp_b、repl_A／B／C", "席位被生成式工具取代的侵蝕與損失", "取代率與可被取代占比上升 → 席位指數下降 → 營收下降"),
          ("Thesis", "ai_arr_26、ai_rev_26、g_ai27_*、g_ai32_*、price_0、dp_A／B／C、ai_sh_c", "AI-first 營收（AI 增量）與生成請求量", "AI-first ARR 成長與單價上升 → 增量營收上升"),
          ("Thesis", "tok_*、ctx_m、succ、mix_*、tkp_*、route、tk_pscale、link_pass、pd_tok、emb_pct、emb_g（Tokenomics 快照）", "增量推論成本與損益兩平單價", "token 價格與用量上升 → 推論成本上升 → AI 淨效果下降"),
          ("PL", "ng_cogs、inc_m、sbc_pct、sbc_inc、adj_pct、cogs_adj_sh", "毛利、營業利益、EPS（GAAP 與非 GAAP）", "增量利益率上升 → 營業利益率上升"),
          ("CF", "da_pct、cx_pct、nwc_k、tax、int_y、ie_0、bb_pct", "FCFF、收支關卡、現金與股數", "資本支出上升 → FCFF 下降；營運資金流入上升 → FCFF 上升"),
          ("Val", "rf、beta、erp、kd_pre、g_tv、ronic_sp、ps_peer、rel_mult、w_dcf、股數（sh_basic、rsu_dil、forfeit、opt_dil）", "DCF、Comparable、加權目標價、投資建議", "WACC 上升 → DCF 下降；同業 P/S 與係數上升 → Comparable 上升")]
    for i, rw in enumerate(mp):
        for j, v in enumerate(rw):
            f_(RD, f"{L_(j + 1)}{12 + i}", v)
    f_(RD, "A20", "版本要點", bold=True)
    f_(RD, "A21", "v0.4：前一版為 v0.3（2026-12-18；成品在 dist/_待刪除/）；本版只改同業法口徑（成長比期間、係數範圍、每股除數）與同業季度資料，營運假設不變；影響拆解見 README.md。v0.3：滾入 Q4 FY2026 實績並重設 FY2027 起的席位、單價、取代率與 AI-first 起點。")
    f_(RD, "A22", "官方分部：單一應報導分部（FY2026 起）；營收線 CMP、BP&C、其他訂閱、產品、服務與其他；對帳核對列為 0（PL 頁各情境區塊、Hist 頁）；舊分部 FY2023–FY2025 對帳至營收（Hist 頁）。")
    f_(RD, "A23", "推論成本讀 Tokenomics v22.0 快照（data/tokenomics_snapshot_v22.0.json）；不自行估 token 價格；圖像與影片生成的推論成本無 Tokenomics 名稱，標「待 AI供應鏈 登錄」並以文字任務量級為 Analogy；價格年降標「待 AI供應鏈 登錄」。")
    f_(RD, "A24", "研究包：data/research_adobe.md、facts_adobe.csv、segments.json。")
    f_(RD, "A25", "模型狀態（README、Sens、HTML 三處 build_id 相同；Sens 頁比對輸入指紋）", bold=True)
    f_(RD, "A26", f'="build_id "&Sens!D{SENS["bid"]}&"；模型狀態 "&Sens!D{SENS["status"]}&"（Sens 與 Recon 反解為建置快照：只在 Excel 改 In 頁而未重跑 make_v03.sh 時顯示 STALE）"')
    f_(RD, "A28", "市場資料日期、失效條件與可證偽指標", bold=True)
    f_(RD, "A29", tf("市場資料日期：現價 ", ("px_date", "yyyy-mm-dd"), f"（{HI.PXC['source'].split('（')[0]}；經 px.py 讀取）；rf ", ("rf_date", "yyyy-mm-dd"), f"（{HI.PXR['source'].split('（')[0]}）；同業 P/S 最舊 ", ("ps_peer_date", "yyyy-mm-dd"), "；賣方共識 ", ("c_date", "yyyy-mm-dd"), "（Q4 財報前，已過期）；公司指引 2026-12-09（Q4 FY2026，含 FY2027 目標）；逾期核對見 Recon 第 4 節。"))
    f_(RD, "A30", "下一個事件：10-K FY2026（預計 2027-01，期末股數、選擇權與租賃附註）；Q1 FY2027 財報（約 2027-03；公司指引營收 7,300–7,350，含第 53 週）；Anil Chakravarthy 2026-12-01 接任執行長（Narayen 轉任董事會執行主席（Executive Chair））；財務長由代理財務長 Steve Day 代理。共識與指引屆時更新。")
    f_(RD, "A31", tf("承重 Assumed 1（增量非 GAAP 營業利益率 inc_m，取 FY2026 對 FY2025 斜率；Q3 單季斜率為低案，全期持平為高案；反解值見 Recon 第 3 節）。可證偽指標：FY2027 各季非 GAAP 營業利益率；模型 FY2027 ", (f"PL!G{PBB['ngopm']}", "0.0%"), "，FY2032 ", (f"PL!L{PBB['ngopm']}", "0.0%"), "。"))
    f_(RD, "A32", tf("承重 Assumed 2（席位取代：repl_*、exp_c、exp_b；席位數公司未揭露）。可證偽指標：Total Adobe ARR 年增（FY2026 年底 9.5%；公司 FY2027 目標約 3%）、Creativity 訂閱營收年增（Q4 6%；FY2027 目標約持平）、創意訂閱續約率與每席位單價；模型 FY2027 CMP 席位指數 ", (f"Thesis!G{TBB['Sc']}", "0.000"), "（FY2026＝1）。"))
    f_(RD, "A33", tf("承重 Assumed 3（AI-first ARR 路徑 g_ai27_*、g_ai32_*）。可證偽指標：AI-first 營收（FY2026 超過 450 百萬美元；公司 FY2027 目標超過 850）與 Firefly 點數用量；模型 FY2027 年底 AI-first ARR US$M ", (f"Thesis!G{TBB['arr']}", "#,##0"), "。"))
    f_(RD, "A34", "失效條件（可觀察）：FY2027 各季 Creativity 訂閱營收（扣第 53 週）年減超過 3%，或年底 ARR 年增低於 2%（侵蝕快於情境 B）；AI-first 營收 FY2027 低於 750（情境 C 路徑）；非 GAAP 營業利益率低於 42%（託管與推論成本壓縮毛利）；Semrush 與 Topaz 整合失敗減損。")
    f_(RD, "A36", "風險登錄", bold=True)
    for j, h in enumerate(["風險", "是否建模", "理由", "觀察指標"], 1):
        f_(RD, f"{L_(j)}37", h, bold=True)
    risks = [("生成式工具（第三方模型與設計工具）取代創意席位", "是（repl_A／B／C × exp_c／exp_b；情境 C）", "席位數與流失公司未揭露；以取代率與可被取代占比兩個 Assumed 呈現", "ARR 年增、創意訂閱續約率、免費增值轉換"),
             ("託管與資料中心成本上升壓縮毛利（Q3 訂閱成本年增 24%，含 AI 推論）", "部分（emb_pct、增量推論成本；增量利益率低案）", "AI 推論成本公司未拆分；Q3 非 GAAP 營業利益率年減 2.3 個百分點", "GAAP 毛利率（Q3 88.7%）、非 GAAP 營業利益率"),
             ("管理層交接（執行長 2026-12-01 起、代理財務長）與 FTC／DOJ 和解", "否（無法量化；不改預測值）", "FY2027 指引已由新管理層提出；和解金額未揭露", "FY2027 各季 ARR 與 Creativity 營收"),
             ("股票薪酬占營收約 8%，費用化後 GAAP 利益率低於非 GAAP", "是（DCF 不加回；sbc_ab 敏感度）", "SBC 依增量斜率延伸", "SBC 占營收、稀釋股數"),
             ("併購整合（Semrush 1,874 已交割；Q4 併購現金 296，推測為 Topaz Labs）與商譽減損（Q2 70）", "部分（Semrush ARR 入 CMP 基期；Q4 併購不入）", "Q4 併購標的與營收新聞稿未寫；減損屬一次性", "商譽減損、併購攤銷、Semrush ARR 成長")]
    for i, rw in enumerate(risks):
        for j, v in enumerate(rw):
            f_(RD, f"{L_(j + 1)}{38 + i}", v)
    f_(RD, "A44", "命題回覆", bold=True)
    f_(RD, "A45", tf("1. AI 為 Adobe 帶來增量還是侵蝕：FY2032 情境 A／B／C 的 AI 淨效果 US$M ", (f"Thesis!L{TB['A']['net']}", "#,##0"), "／", (f"Thesis!L{TB['B']['net']}", "#,##0"), "／", (f"Thesis!L{TB['C']['net']}", "#,##0"),
                    "（AI-first 營收減席位取代損失與增量推論成本）；AI-first 營收在情境 A 占 FY2032 營收 ", (f"Thesis!L{TB['A']['aiRev']}/Thesis!L{TB['A']['rev']}", "0.0%"), "。"))
    f_(RD, "A46", tf("2. 推論成本是否吃掉毛利：情境 B 的 FY2032 推論成本占非 GAAP 營業成本 ", (f"Thesis!L{TB['B']['share']}", "0.0%"), "；每生成請求推論成本占單價 ", ("Thesis!D9", "0.0%"), "；損益兩平每請求單價 US$", (f"Thesis!L{TB['B']['brk']}", "0.0000"), "。"))
    f_(RD, "A47", tf("3. 現價隱含什麼：FY2028 起現金流須為情境 B 基準的 ", (f"RevDCF!B{RVA['evx']}", "0.0"), " 倍；或目標時點每股 TTM 營收的 P/S 為 ", (f"RevDCF!B{RVA['spe']}", "0.00"), " 倍（模型採用 ", (f"RevDCF!C{RVA['spe']}", "0.00"), "）。"))
    f_(RD, "A49", "未做先驗：本版未套用任何先驗（依工作單先跳過）；公開 repo，內容只含公司與市場事實。")
    f_(RD, "A50", "不適用：算力 MW、Tokenomics 自用 AI 讀法 2、Wattonomics（Adobe 不自建算力，推論成本向模型商與雲端購買）。")
    f_(RD, "A51", "不適用：三層協調（Coord 頁、C0、兩讀數）：非 Siliconomics 覆蓋。")
    f_(RD, "A52", "未做：現金稅率橋（原則第 10 節第 40 條）；事件型尾端 Sens；選擇權庫藏股法（履約價與餘額未找到）；其他營運資產負債變動（只取遞延營收變動為代理）；Q4 併購（標的未寫，不入模型）；第 53 週的利潤（只以增量利益率計，未單獨建模）；每請求 token 公司揭露（未找到，以 Tokenomics 類比）。")
    f_(RD, "A53", "後續待辦：改讀 software_ai/unit_economics 的 S 原型；補公司揭露的席位與單價；10-K FY2026 申報後把評價日移到 2026-11-27（期末現金、債務、股數同日）；考慮把 CMP 拆成 Creativity 與 CXO 兩條（公司 FY2027 起的新分類）。")
    f_(RD, "A54", "工作單 G2 十條落實：見 data/research_adobe.md 末節與 README.md。")
    f_(RD, "A57", tf("相對倍數與口徑（G5.1、G6）：係數 ", ("rel_mult", "0.00"), "（P/S 歷史讀數 ", ("rm_ps", "0.00"), " 與前瞻 PSG 讀數 ", ("rm_psg_fwd", "0.00"), " 的幾何平均；工具 TTM 法 PSG 讀數 ", ("rm_psg", "0.00"), "、TTM 法基準 1.098 列為高案）。Comparable 主腿為 P/S 口徑：同業中位 P/S ", ("ps_peer", "0.00"),
                    f"（價格日 {HI.PPD}；{HI.PP_N} 家同業，逾期 {HI.PP['n_stale']} 家；中位為 {HI.PP_MED_NAME}）。"))
    f_(RD, "A58", tf("股票薪酬加回對照（G5.3）：DCF（加回）每股價值 US$", (f"Val!B{VR['ab_ps0']}", "0.00"), "（評價日）、目標價 US$", (f"Val!B{VR['ab_tp']}", "0.00"), "，相對現價 ", (f"Val!B{VR['ab_up']}", "+0.0%;-0.0%"), "；只作對照，不進加權目標價。"))
    f_(RD, "A56", tf("加權目標價 US$", (f"Val!B{VR['tp']}", "0.00"), "，現價 US$", ("px", "0.00"), "，評等", (f"Val!B{VR['rec']}", "@"), "；席位取代的侵蝕與 AI-first 增量的相對大小見 Thesis 頁。"))
    RD.column_dimensions["A"].width = 120


def sens_sheet(wb, S, sens, build_id, inhash):
    f_(S, "A1", "Sens — 一次改一個輸入（In 頁敏感度低／高值），整本活頁簿以 LibreOffice 重算後的加權目標價（Val 頁）與 DCF、Comparable 單法目標價；由 敏感度程式 產生。")
    f_(S, "A2", "相對基準＝案例目標價 ÷ 基準加權目標價 − 1。token 價格高案只動成本一邊（上界）；另列價格與成本聯動案與路由案（工作單 G2.2）。情境專屬列（席位取代率、採用率、單價變動）以 A／B／C 三情境並列為其區間，不另列案。")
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
    f_(SR, "A1", "Sources — 來源（編號、文件、日期、網址、標記、用途）；逐列出處見 data/facts_adobe.csv", bold=True)
    for j, h in enumerate(["編號", "文件", "日期", "網址", "標記", "用途"], 1):
        f_(SR, f"{L_(j)}3", h, bold=True, fill=HDR)
    import facts_adobe as FH
    for i, (k, (url, doc, tag_, use_)) in enumerate(FH.SRC.items()):
        for j, v in enumerate([f"S{i + 1:02d}", doc, "", url, tag_, use_]):
            f_(SR, f"{L_(j + 1)}{4 + i}", v)
    n = 4 + len(FH.SRC)
    f_(SR, f"A{n}", f"S{len(FH.SRC) + 1:02d}")
    f_(SR, f"B{n}", "Tokenomics v22.0 快照（data/tokenomics_snapshot_v22.0.json）")
    f_(SR, f"C{n}", "2026-11-29")
    f_(SR, f"D{n}", "複製自 software_ai/hubspot/data（同版 v22.0 快照與 tk_names.txt）")
    f_(SR, f"E{n}", "Derived")
    f_(SR, f"F{n}", "每任務 token、token 市場價、成功率（Analogy）")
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
