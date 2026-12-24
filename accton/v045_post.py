# 智邦 v0.4.5（2026-11-15）後處理：個股 HTML 版面規格 v1.3（樣板 NVIDIA v0.3.10、Broadcom、Astera Labs；同 lineage 緯穎 v0.2.6 wiwynn/v026_post.py）＋三層協調 C0（實績）公司實績對帳（規則 v1.4.2）。
# 只新增，不改既有數值格（以 tools/xlsx_diff.py 對 v0.4.4 逐格比對）：
#   Hist 頁（新）：損益表歷史 FY2023–FY2025（S&P Global Market Intelligence，經 stockanalysis.com；FY2022 營收與淨利只供年增率）
#   PL 頁末：標準損益表（FY2023A–FY2025A 實績＋FY2026E–FY2031E 情境 B；IFRS 合併財報、歸屬母公司，標 GAAP 口徑）、比率區、核對列
#   RevDCF 頁（新）：反向 DCF——現價隱含的營業利益率、營收規模、WACC 與 Comparable 倍數；只讀其他頁，無任何頁引用本頁
#   Val 頁末：0.7 四個目標價並列（HTML 用）
#   Sens 頁末：目標價敏感度：業務主因（整本重算快照 accton/sens.json）與「加權目標價相對基準」白話表（HTML 敏感度主圖用）
#   README 頁末：v1.3 展示層白話列（橫幅說明、重點觀察 ≤5 點、分部營收推導說明、本版要點）
#   Coord 頁末：C0 由下往上對帳（讀哪一層、哪一版；讀取層級同源列不判定）＋第 4 節 C0（實績）：2026 年 1–10 月月營收 vs 層級隱含值（同源校準，無可比實績）
# build_accton.py 在 COORD.add_sheet 之後、存檔前呼叫 apply(wb, SIL, here, coord_rows)。
import hashlib, json, os, re
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

VER, BUILT = "0.4.5", "2026-11-15"   # 「v0.4.5 新增」標籤用；現行版號見 NEWVER
NEWVER = "0.4.8"   # v0.4.6（2026-11-15）：3Q26 財報滾入、資產負債表日 2026-09-30（README A1 版號由 build_accton.py 末段改）
BOLD = Font(bold=True); BLUE = Font(color="0000FF"); HDR = PatternFill("solid", fgColor="DDEBF7")
SP = ("S&P Global Market Intelligence 經 stockanalysis.com 損益表頁（https://stockanalysis.com/quote/tpe/2345/financials/income-statement/；2026-11-15 讀取，頁面更新 2026-08-10；"
      "百萬元新台幣，此處換算為十億元；智邦未除權，股數與 EPS 不需還原）")
K = dict(
    cn="智邦", folder="accton", ENV="ACCTON",
    # (鍵, 項目, FY2023, FY2024, FY2025, FY2022（只供年增率）)；金額十億新台幣、EPS 新台幣、股數十億股
    HIS=[
        ("rev", "營收", 84.188, 110.425, 248.320, 77.205),
        ("cogs", "營業成本", 64.926, 87.634, 203.401, None),
        ("gp", "毛利", 19.263, 22.791, 44.919, None),
        ("opx", "營業費用（銷管＋研發）", 7.762, 9.190, 12.784, None),
        ("oi", "營業利益", 11.501, 13.601, 32.135, None),
        ("pti", "稅前利益", 11.732, 15.134, 32.917, None),
        ("tax", "所得稅", 2.812, 3.135, 6.611, None),
        ("nci", "少數股權損益（負值＝少數股權分攤虧損；＝稅前 − 所得稅 − 歸屬母公司淨利）", 0.0, -0.00093, -0.03577, None),
        ("ni_rep", "歸屬母公司淨利（資料來源列示值）", 8.920, 12.000, 26.342, 8.166),
        ("eps_b", "EPS（基本，新台幣）", 15.99, 21.49, 47.13, None),
        ("eps_d", "EPS（稀釋，新台幣；資料來源列示值）", 15.86, 21.35, 46.79, None),
        ("sh_b", "流通股數（十億股；基本加權）", 0.558, 0.559, 0.559, None),
        ("sh_d", "稀釋加權股數（十億股）", 0.563, 0.562, 0.563, None),
    ],
    SP=SP, SP22="；FY2022 取同頁（營收 77,205、淨利 8,166 百萬元）",
    PLB="情境 B：",
    R=dict(rev="營收", gp="毛利", opx="營業費用", oi="營業利益", ni="稅後淨利", sh="股數", eps="EPS"),
    nci_mode="hist", ext_mode="named",
    EXT=dict(title="三情境延伸到 FY2032", rev="營收", ni="淨利（延伸表）", sh="稀釋股數", eps="EPS（延伸表）"),
    PXL="現價（2026-11-20 收盤）",
    GAAP_NOTE=("口徑：GAAP（IFRS 合併財報；淨利為歸屬母公司，與公司公告及本模型 Q 頁一致）。智邦不另編 Non-GAAP，市場共識與公司法說皆用合併財報口徑，故本表用 GAAP。"
               "歷史 EPS 為基本 EPS；稀釋 EPS 在表末對照列。"
               "預測期模型只推營業利益與「淨利 ÷ 營業利益」一個係數（涵蓋業外、稅、少數股權），本表把它拆成：其他收入＝營業利益 × FY2025 實績比例、少數股權損益＝稅前利益 × FY2025 實績比例、"
               "所得稅＝稅前利益 − 少數股權損益 − 淨利（由模型淨利倒推，等於隱含有效稅率）。這幾列是展示用拆分，不回饋計算、不改淨利與目標價。"),
    RV_NOTE=("智邦 FY2027 三情境相同（顆數係數從 CY2028 起），營收年增約五成，所以 FY2027 視為錨點、不隨反解變動"),
    COMP_NOTE="同業前瞻 P/E 中位數 × 智邦十年相對同業倍數比 × 約一年後前瞻 EPS（情境加權）",
    BIZ=[  # (白話標籤, 低案設定, 高案設定, 鍵)；設定＝ACCTON_OVR 覆寫的 In 輸入（lo／hi 取 In 頁敏感度低／高欄；mf、tf＝引擎產業量係數）
        ("白牌交換器份額（相對值 0.80／0.70／0.65 ～ 1.1）", "rel_27=lo;rel_28=lo;rel_29=lo", "rel_27=hi;rel_28=hi;rel_29=hi", "白牌份額"),
        ("白牌占比（35% 持平 ～ 55%／60%）", "wb_26=lo;wb_27=lo;wb_28=lo;wb_29=lo", "wb_26=hi;wb_27=hi;wb_28=hi;wb_29=hi", "白牌占比"),
        ("乙太網路占比（70%／75% ～ 80%／92%）", "eth_26=lo;eth_27=lo;eth_28=lo;eth_29=lo", "eth_26=hi;eth_27=hi;eth_28=hi;eth_29=hi", "乙太網路占比"),
        ("AI 交換器市場（FY2027 起 ×0.8 ～ ×1.2）", "mf=0.8", "mf=1.2", "交換器市場"),
        ("每顆 Trainium 營收相對值（0.65／0.55／0.50 ～ 1.1）", "nrel_27=lo;nrel_28=lo;nrel_29=lo", "nrel_27=hi;nrel_28=hi;nrel_29=hi", "Trainium 每顆"),
        ("Trainium 顆數（FY2027 起 ×0.8 ～ ×1.2）", "tf=0.8", "tf=1.2", "Trainium 顆數"),
        ("FY2026 網路應用產品占營收（42% ～ 58%）", "ns26=lo", "ns26=hi", "營收拆分"),
        ("網路應用產品毛利率低於交換器（3 ～ 10 個百分點）", "d_nap=lo", "d_nap=hi", "毛利率差距"),
        ("非 AI 營收成長（0% ～ 12%／10%）", "g_nai27=lo;g_nai28=lo;g_nai29=lo", "g_nai27=hi;g_nai28=hi;g_nai29=hi", "非 AI 成長"),
        ("營業費用彈性（營業費用年增 ÷ 營收年增：0.4 ～ 0.8）", "phi=lo", "phi=hi", "營業費用彈性"),
        ("淨利 ÷ 營業利益（0.75 ～ 0.84）", "nio_f=lo", "nio_f=hi", "淨利係數"),
    ],
)


VER47 = ("v0.4.7（2026-11-16）：現價與同業報價改 2026-11-13 收盤（工作單 px1113）：現價 1,380 → 1,520；同業前瞻 P/E 中位數 11.84 → 12.80；加權目標價 2,316.99 → 2,243.78；上檔空間 +67.9%（強力買進）→ +47.6%（買進）。"
         )
VER46 = ("v0.4.6（2026-11-15）：滾入 3Q26 財報（公開資訊觀測站 t164sb04）：FY2026 錨點改為 1–3Q26 財報實績＋4Q26 假設（4Q 假設不改）；"
         "DCF 資產負債表日 2026-06-30 → 09-30（t164sb03；借款含一年內到期長期借款、2026-07 已發放股利不再扣）；評價用股數改 9-30 股本 ÷ 面額 − 庫藏股。")


VER50 = ("4Q26 改用公司實績：10 月 446.63 億、11 月 466.0 億，12 月取兩月平均，季增由假設 3% 改 13.4%；4Q26 毛利率 18.5% → 19.9%（法說後外資估計；3Q26 實績 17.63%）；"
         "同業前瞻 P/E 改為收盤價 ÷ 三季財報後的未來 12 個月共識每股盈餘；同業法的每股盈餘改用「股價日＋12 個月」起算的一年，由股價日自動算；保守情境 2029 年顆數係數改讀上游 0.512（原 0.60）；寫入 2026-12-18 出口管制名單事件，斷料沒有計入目標價，試算列在 Sens 頁最後的「讀法與事件試算」。各項單獨影響見 repo accton/README.md")
BIS = ["出口管制事件（v0.5 新增）：2026-12-18 美國商務部工業安全局把華運國際物流列入實體清單，別名欄列有「Accton Technology Corporation」，也就是智邦的英文公司名（聯邦公報文件 2026-26009 原文）。名單 12 月 18 日生效：受美國出口管制規則管轄的所有品項都要許可，審查政策為推定拒絕。智邦股價 12 月 22 日、23 日連兩天跌停。",
       "公司說法（Interested-party）：與華運沒有股權或控制關係，往來只有倉庫租賃與報關貨運，已即刻暫停；12 月 24 日公告已向美國商務部最終用戶審查委員會遞交書面申請，要求把智邦的名稱從別名欄移除，對方已確認收件、審查中，時程未說明。",
       "目標價沒有計入斷料：假設美國晶片與設計軟體供應不中斷、客戶不轉單。Sens 頁最後的「讀法與事件試算」列出停供一季、兩季與永久失去份額時的目標價；傷害主要來自客戶轉單，不是單純晚一兩季出貨。"]
BIS_SRC = ("[Verified／實體清單原文；Interested-party／公司重大訊息經媒體轉述] v0.5：實體清單別名與公司申請更正（聯邦公報 2026-26009；中央社 2026-12-19、經濟日報 2026-12-24）", "https://public-inspection.federalregister.gov/2026-26009.pdf；https://cna.com.tw/news/afe/202612190163.aspx；https://udn.com/news/story/7240/9960916")


def _umv(wb, key):   # In 頁顆數係數（讀台積電成品的值；v0.5／v0.6 起不寫死）
    ws = wb["In"]
    return next(ws.cell(r, 5).value for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == key)


def lit(t):   # Excel 公式字串常數上限 255 字元：切段以 & 相接
    t = t.replace('"', '""')
    return "&".join('"' + t[i:i + 200] + '"' for i in range(0, len(t), 200)) or '""'


def F(*parts):
    return "=" + "&".join(lit(p[1]) if isinstance(p, tuple) else p for p in parts)


T = lambda s: ("t", s)


def lab(ws, prefix, start=1, col=1, exact=False):
    for r in range(start, ws.max_row + 1):
        v = ws.cell(r, col).value
        if isinstance(v, str) and ((v.strip() == prefix) if exact else v.strip().startswith(prefix)):
            return r
    raise KeyError((ws.title, prefix))


def dn(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


# ---------- Hist：損益表歷史 ----------
HIS = K['HIS']; SP = K['SP']


def hist_is(wb):
    H = wb.create_sheet("Hist", index=wb.sheetnames.index("Q") + 1)
    H["A1"] = (f"Hist — {K['cn']}損益表歷史（v{VER} 新增；PL 頁「標準損益表」的歷史三年與年增率用）。金額：十億新台幣；EPS：新台幣。"
               "FY(t)＝CY(t)。來源為第三方彙整（S&P Global Market Intelligence），未逐項對公司年報原文；與模型 Q 頁 FY2025 可能有口徑或四捨五入差異，見表末對照列")
    H["A1"].font = BOLD
    r = 3
    for j, h in enumerate(["鍵", "項目", "FY2023", "FY2024", "FY2025", "FY2022（只供年增率）", "標記", "來源"], 1):
        c = H.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    rows = {k: r + i for i, (k, *_) in enumerate(HIS)}
    for k, labl, v23, v24, v25, v22 in HIS:
        H.cell(r, 1, f"h_{k}"); H.cell(r, 2, labl)
        for col, y, v in (("C", "23", v23), ("D", "24", v24), ("E", "25", v25), ("F", "22", v22)):
            if v is None: continue
            c = H[f"{col}{r}"]; c.value = v; c.font = BLUE
            c.number_format = "0.00" if k.startswith("eps") else "#,##0.000"
            dn(wb, f"h_{k}_{y}", f"Hist!${col}${r}")
        H.cell(r, 7, "Verified／第三方彙整"); H.cell(r, 8, SP + (K["SP22"] if k in ("rev", "ni_rep") else ""))
        r += 1
    r += 1
    H.cell(r, 1, "核對（應為 0）").font = BOLD; r += 1
    chk = {}

    def crow(key, text, f, fmt="0.000"):
        nonlocal r
        H.cell(r, 1, text)
        for col in "CDE":
            H[f"{col}{r}"] = f.format(c=col, **{k: f"{col}{v}" for k, v in rows.items()}); H[f"{col}{r}"].number_format = fmt
        chk[key] = r; r += 1
    crow("c1", "營收 − 營業成本 − 毛利", "={rev}-{cogs}-{gp}")
    crow("c2", "毛利 − 營業費用 − 營業利益", "={gp}-{opx}-{oi}")
    crow("c3", "稅前利益 − 所得稅 − 少數股權損益 − 歸屬母公司淨利（列示值；四捨五入差 ≤ 0.001）", "={pti}-{tax}-{nci}-{ni_rep}")
    crow("c4", "歸屬母公司淨利 ÷ 流通股數 − 基本 EPS（資料來源股數為百萬股四捨五入，差 ≤ 0.05）", "={ni_rep}/{sh_b}-{eps_b}", "0.000")
    r += 1
    H.cell(r, 1, "對照：歷史（本頁，S&P Global）− 模型 FY2025A（Q 頁）。非零差異＝兩個來源口徑或四捨五入不同；模型既有 FY2025 欄不改").font = BOLD; r += 1
    for key, text, h_k, a_nm in (("d_rev", "營收", "rev", "a25_rev"), ("d_gp", "毛利", "gp", "a25_gp"), ("d_oi", "營業利益", "oi", "a25_oi"), ("d_ni", "歸屬母公司淨利", "ni_rep", "a25_ni"), ("d_eps", "EPS（基本）", "eps_b", "a25_eps")):
        if a_nm not in wb.defined_names:
            continue
        H.cell(r, 1, f"差異：{text}（本頁 − Q 頁 FY2025）")
        H[f"E{r}"] = f"=E{rows[h_k]}-{a_nm}"; H[f"E{r}"].number_format = "0.000"; chk[key] = r; r += 1
    H.column_dimensions["A"].width = 52; H.column_dimensions["B"].width = 44
    for c in "CDEF": H.column_dimensions[c].width = 14
    H.column_dimensions["H"].width = 100
    return rows


# ---------- PL：標準損益表 ----------
YR = list(range(2023, 2032))
COLS = "CDEFGHIJK"


def dep_years(SIL):
    ys = [y for y in (2026, 2027, 2028, 2029) if SIL.RECO_FLAG.get(y) == 1]
    out = set(ys)
    if 2029 in ys:
        out |= {2030, 2031}   # 延伸期由 FY2029 路徑收斂而來
    return out


def pl_standard(wb, SIL):
    P = wb["PL"]; D = wb["DCF"]
    rb = lab(P, K["PLB"])
    g = lambda p: lab(P, p, rb, exact=True)
    KR = K["R"]
    R = dict(rev=g(KR["rev"]), gp=g(KR["gp"]), oi=g(KR["oi"]), ni=g(KR["ni"]), sh=g(KR["sh"]), eps=g(KR["eps"]))
    R["opx"] = g(KR["opx"]) if KR.get("opx") else None
    if K["nci_mode"] == "model":
        R["nci"] = lab(P, KR["nci"], rb); R["cons"] = g(KR["cons"])
    if K["ext_mode"] == "inblock":   # 緯穎：FY2030–FY2032 收斂法與情境 B 區塊同欄（H、I、J 欄），不另有延伸表
        X = {k: R[k] for k in ("rev", "ni", "sh", "eps")}
    elif K["ext_mode"] == "named":   # 延伸表（標題列 K["EXT"]["title"] 之後的「情境 B」列起；FY2030、FY2031 在 H、I 欄）
        E_ = K["EXT"]; xt = lab(P, E_["title"]); xb = lab(P, "情境 B", xt, exact=True)
        X = {k: lab(P, E_[k], xb, exact=True) for k in ("rev", "ni", "sh", "eps")}
    elif K["ext_mode"] == "block":
        xb = lab(P, "延伸｜情境 B")
        X = {k: lab(P, p, xb, exact=True) for k, p in (("rev", "營收（延伸）"), ("ni", "淨利（延伸）"), ("sh", "股數（延伸）"), ("eps", "EPS（延伸）"))}
    else:   # 摘要區塊（情境 B）H、I 欄＝FY2030、FY2031；股數＝淨利 ÷ EPS
        sb = lab(P, "情境 B", exact=True); SR = K["SUM_R"]
        X = {"rev": lab(P, SR["rev"], sb, exact=True), "ni": lab(P, SR["ni"], sb, exact=True), "eps": lab(P, SR["eps"], sb, exact=True)}
    db = lab(D, "情境 B（基準）"); d_ebit = lab(D, "營業利益 EBIT", db)
    dep = dep_years(SIL)
    r = P.max_row + 3
    s0 = r
    P.cell(r, 1, f"標準損益表（v{VER} 起；個股 HTML 版面規格 v1.3 D 節）：歷史三年（FY2023–FY2025 實績，Hist 頁）＋FY2026E–FY2031E（情境 B 基準；FY2026 為錨點＝1H26 實績＋3Q 營收實績＋假設）。NT$B；EPS 新台幣。"
                 "只引用本頁上方、Hist、DCF 頁，不回饋任何計算").font = BOLD; r += 1
    P.cell(r, 1, K["GAAP_NOTE"])
    r_note = r; r += 1
    P.cell(r, 1, "FY2026E＝錨點；FY2027E–FY2029E＝情境 B 由下而上；FY2030E–FY2031E＝延伸期（收斂法只推營收與淨利，營業利益取 DCF 頁情境 B＝淨利 ÷ 淨利係數）。"
                 "延伸期毛利率沿用前一年，據以算出營業成本與毛利；營業費用＝毛利 − 營業利益（殘差，不是假設；外部稽核優化 W3-2）；隱含營業費用率見表末揭露列（目標價用延伸期淨利，不受影響）")
    r_note2 = r; r += 1
    hdr = ["項目", "單位"] + [f"FY{y}{'A' if y <= 2025 else 'E'}" + ("（對帳中）" if y in dep else "") for y in YR] + ["說明"]
    for j, h in enumerate(hdr, 1):
        c = P.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r_hdr = r; r += 1
    L = {}

    def row(key, label, unit, cells, fmt, note=""):
        nonlocal r
        P.cell(r, 1, label); P.cell(r, 2, unit)
        for col, v in zip(COLS, cells):
            if v is None: continue
            P[f"{col}{r}"] = v; P[f"{col}{r}"].number_format = fmt
        if note: P.cell(r, 12, note)
        L[key] = r; r += 1
    M = "#,##0.0"; PCT = "0.0%"
    fc = lambda key: [f"=PL!{c}{R[key]}" for c in "DEFG"]            # FY2026E–FY2029E（PL 情境 B 區塊 D–G 欄）
    xe = lambda key: [f"=PL!H{X[key]}", f"=PL!I{X[key]}"]            # FY2030E–FY2031E（延伸表或摘要區塊 H、I 欄）
    h3 = lambda k: [f"=h_{k}_23", f"=h_{k}_24", f"=h_{k}_25"]
    row("rev", "營收", "NT$B", h3("rev") + fc("rev") + xe("rev"), M)
    row("yoy", "營收年增率（YoY）", "%", ["=C{rev}/h_rev_22-1".format(**L)] + [f"={c}{L['rev']}/{p}{L['rev']}-1" for p, c in zip(COLS, COLS[1:])], PCT)
    r_c = r
    row("cogs", "營業成本（COGS）", "NT$B", h3("cogs") + [f"=F{L['rev']}-F{r_c + 1}", f"=G{L['rev']}-G{r_c + 1}", f"=H{L['rev']}-H{r_c + 1}", f"=I{L['rev']}-I{r_c + 1}",
                                                          f"=J{L['rev']}*(1-I{r_c + 2})", f"=K{L['rev']}*(1-J{r_c + 2})"], M,
        "FY2030E、FY2031E＝營收 ×（1 − 前一年毛利率）")
    row("gp", "毛利", "NT$B", h3("gp") + fc("gp") + [f"=J{L['rev']}-J{L['cogs']}", f"=K{L['rev']}-K{L['cogs']}"], M)
    row("gm", "毛利率", "%", [f"={c}{L['gp']}/{c}{L['rev']}" for c in COLS], PCT, "FY2030E、FY2031E＝前一年（沿用）")
    r_o = r
    opx_fc = fc("opx") if R["opx"] else [f"=PL!{c}{R['gp']}-PL!{c}{R['oi']}" for c in "DEFG"]
    row("opx", "營業費用（銷管＋研發）", "NT$B", h3("opx") + opx_fc + [None] * 2, M,
        "FY2030E、FY2031E＝毛利 − 營業利益（殘差，不是假設；隱含費用率見表末揭露列）" + ("" if R["opx"] else "；預測期營業費用＝毛利 − 營業利益（模型以營業費用成長推導，與此式相同）"))
    row("oi", "營業利益", "NT$B", h3("oi") + fc("oi") + [f"=DCF!F{d_ebit}", f"=DCF!G{d_ebit}"], M, "FY2030E、FY2031E 取 DCF 頁情境 B 的營業利益（延伸期由淨利反推；不改）")
    row("opm", "營業利益率", "%", [f"={c}{L['oi']}/{c}{L['rev']}" for c in COLS], PCT)
    ro = "(h_pti_25-h_oi_25)/h_oi_25"
    row("oth", "其他收入（淨額：利息、匯兌、投資收益等）", "NT$B", [f"=h_pti_{y}-h_oi_{y}" for y in ("23", "24", "25")] + [f"={c}{L['oi']}*{ro}" for c in "FGHIJK"], M,
        "歷史＝稅前利益 − 營業利益；預測＝營業利益 × FY2025 實績比例（展示用拆分）")
    row("pti", "稅前利益", "NT$B", [f"={c}{L['oi']}+{c}{L['oth']}" for c in COLS], M)
    r_t = r
    nm = K["nci_mode"]
    if nm == "none":
        tax_f = [f"={c}{L['pti']}-{c}{r_t + 2}" for c in "FGHIJK"]
        nci_f = ["=0"] * 6
        tax_note, nci_note = "預測＝稅前利益 − 淨利（無少數股權；由模型淨利倒推）", "預測＝0（合併財報無少數股權損益）"
    elif nm == "model":
        # 緯創：FY2026E–FY2029E 取模型「合併淨利（含非控制權益）」與「非控制權益」列；FY2030E–FY2031E 無模型列，沿用 FY2029E 非控制權益 ÷ 稅前利益
        tax_f = [f"={c}{L['pti']}-PL!{s}{R['cons']}" for c, s in zip("FGHI", "DEFG")] + [f"={c}{L['pti']}-{c}{r_t + 1}-{c}{r_t + 2}" for c in "JK"]
        nci_f = [f"=PL!{s}{R['nci']}" for s in "DEFG"] + [f"={c}{L['pti']}*$I{r_t + 1}/$I{L['pti']}" for c in "JK"]
        tax_note = "FY2026E–FY2029E＝稅前利益 − 模型合併淨利（含非控制權益）；FY2030E–FY2031E＝稅前利益 − 少數股權損益 − 淨利"
        nci_note = "FY2026E–FY2029E＝模型非控制權益（（1 − 持股）× 緯穎淨利）；FY2030E–FY2031E＝稅前利益 × FY2029E 比例（模型無延伸期此列）"
    else:
        tax_f = [f"={c}{L['pti']}-{c}{r_t + 1}-{c}{r_t + 2}" for c in "FGHIJK"]
        nci_f = [f"={c}{L['pti']}*h_nci_25/h_pti_25" for c in "FGHIJK"]
        tax_note, nci_note = "預測＝稅前利益 − 少數股權損益 − 淨利（由模型淨利倒推）", "預測＝稅前利益 × FY2025 實績比例（展示用拆分）"
    row("tax", "所得稅", "NT$B", h3("tax") + tax_f, M, tax_note)
    row("nci", "少數股權損益", "NT$B", h3("nci") + nci_f, M, nci_note)
    row("ni", "稅後淨利（歸屬母公司）", "NT$B", h3("ni_rep") + fc("ni") + xe("ni"), M, "歷史＝資料來源列示值（Hist 頁）")
    row("nm", "淨利率", "%", [f"={c}{L['ni']}/{c}{L['rev']}" for c in COLS], PCT)
    sh_x = xe("sh") if K["ext_mode"] in ("block", "inblock", "named") else [f"=H{L['ni']}/PL!H{X['eps']}", f"=I{L['ni']}/PL!I{X['eps']}"]
    row("sh", "股數（十億股）", "十億股", h3("sh_b") + fc("sh") + sh_x, "0.000", "歷史＝流通股數；預測＝模型股數（不含稀釋）" + ("" if K["ext_mode"] in ("block", "inblock", "named") else "；FY2030E–FY2031E＝淨利 ÷ EPS"))
    row("eps", "EPS（基本；新台幣）", "NT$", h3("eps_b") + fc("eps") + xe("eps"), "0.00", "歷史＝資料來源列示基本 EPS；預測＝淨利 ÷ 模型股數")
    P.cell(r, 1, "比率").font = BOLD; r_ratio = r; r += 1
    row("r_yoy", "營收年增率", "%", [f"={c}{L['yoy']}" for c in COLS], PCT)
    row("r_gm", "毛利率", "%", [f"={c}{L['gm']}" for c in COLS], PCT)
    row("r_opm", "營業利益率", "%", [f"={c}{L['opm']}" for c in COLS], PCT)
    row("r_nm", "淨利率", "%", [f"={c}{L['nm']}" for c in COLS], PCT)
    row("r_niy", "淨利年增率（YoY）", "%", ["=C{ni}/h_ni_rep_22-1".format(**L)] + [f"={c}{L['ni']}/{p}{L['ni']}-1" for p, c in zip(COLS, COLS[1:])], PCT, "FY2023 的基期＝FY2022 淨利（Hist 頁）")
    row("etr", "有效稅率（所得稅 ÷ 稅前利益；預測為隱含值）", "%", [f"={c}{L['tax']}/{c}{L['pti']}" for c in COLS], PCT)
    P.cell(r, 1, "稀釋 EPS 對照（歷史；預測不估稀釋）").font = BOLD; r_dil = r; r += 1
    row("g_epsd", "EPS（稀釋；資料來源列示值）", "NT$", h3("eps_d"), "0.00", "稀釋加權股數見 Hist 頁")
    P.cell(r, 1, "核對（應為 0）").font = BOLD; r_chk = r; r += 1
    row("c1", "核對：營收 − 營業成本 − 毛利", "NT$B", [f"={c}{L['rev']}-{c}{L['cogs']}-{c}{L['gp']}" for c in COLS], "0.000")
    row("c2", "核對：毛利 − 營業費用 − 營業利益（FY2023A–FY2029E；歷史有四捨五入差，≤ 0.001）", "NT$B", [f"={c}{L['gp']}-{c}{L['opx']}-{c}{L['oi']}" for c in COLS[:7]] + [None, None], "0.000")
    # 外部稽核優化 W3-2（2026-11-23；Andy 決定 J3）：延伸期（FY2030E、FY2031E）營業費用改為殘差＝毛利 − 營業利益，使「毛利 − 營業費用 − 營業利益＝0」每一年都成立。
    # 原因：原本營業費用＝營收 × 沿用的費用率，營業利益卻由淨利反推，兩者對不上（差額占營收約 1–4%）。只改營業費用這一列的呈現；毛利、營業利益、淨利、EPS、目標價都不動。
    # 隱含的營業費用率列在下方揭露列（不是新假設，是殘差算出來的結果）。
    for c in "JK":
        P[f"{c}{L['opx']}"] = f"={c}{L['gp']}-{c}{L['oi']}"; P[f"{c}{L['opx']}"].number_format = P[f"I{L['opx']}"].number_format
    row("c2b", "核對：延伸期毛利 − 營業費用 − 營業利益（FY2030E、FY2031E；延伸期營業費用＝毛利 − 營業利益，應為 0）", "NT$B", [None] * 7 + [f"={c}{L['gp']}-{c}{L['opx']}-{c}{L['oi']}" for c in "JK"], "0.000")
    row("c2c", "揭露（不是核對列）：隱含營業費用率＝營業費用 ÷ 營收（FY2030E、FY2031E 的營業費用是殘差，不是假設；FY2029E 欄供對照）", "%", [None] * 6 + [f"={c}{L['opx']}/{c}{L['rev']}" for c in "IJK"], "0.00%")
    row("c3", "核對：稅前利益 − 所得稅 − 少數股權損益 − 稅後淨利（歷史有四捨五入差，≤ 0.001）", "NT$B", [f"={c}{L['pti']}-{c}{L['tax']}-{c}{L['nci']}-{c}{L['ni']}" for c in COLS], "0.000")
    row("c4", "核對：稅後淨利 − 情境 B 摘要（FY2026E–FY2029E）／延伸表（FY2030E–FY2031E）", "NT$B",
        [None] * 3 + [f"={c}{L['ni']}-PL!{s}{R['ni']}" for c, s in zip("FGHI", "DEFG")] + [f"=J{L['ni']}-PL!H{X['ni']}", f"=K{L['ni']}-PL!I{X['ni']}"], "0.000")
    for col in "CDEFGHIJK": P.column_dimensions[col].width = max(P.column_dimensions[col].width or 0, 13)
    L.update(hdr=r_hdr, note=r_note, note2=r_note2, ratio=r_ratio, dil=r_dil, chk=r_chk, start=s0, R=R, X=X)
    return L


# ---------- RevDCF：反向 DCF ----------
def revdcf(wb):
    D = wb["DCF"]
    RV = wb.create_sheet("RevDCF", index=wb.sheetnames.index("DCF") + 1)
    b = lab(D, "情境 B（基準）"); dr = lambda p: lab(D, p, b)
    rv, eb, tx, nop, da, cx, wc, fcf, df, pv, ev, ps = (dr("營收"), dr("營業利益 EBIT"), dr("稅率"), dr("NOPAT"), dr("＋折舊攤銷"), dr("− 資本支出"),
                                                          dr("− 營運資金增加"), dr("無槓桿自由現金流 FCFF"), dr("折現因子"), dr("現值（FCFF"),
                                                          dr("企業價值 EV"), dr("每股價值（評價日）"))
    fr, ty = lab(D, "評價日後占該年度比例"), lab(D, "折現年數（期中")
    tvy = lab(D, "終值折現年數")
    V = wb["Val"]
    vb = lambda p: f"Val!$B${lab(V, p)}"
    feps, pmed, dcf_tp, coef = vb("12 個月後的前瞻 EPS（情境加權）"), vb("同業前瞻 P/E 中位數"), vb("DCF 目標價（情境加權）"), vb("相對倍數調整係數")
    # 外部稽核優化 W4-4（2026-11-23）：讀情境 B 欄（C 欄），與本頁「以情境 B 路徑反解」一致（同美超微 W2-2）。原讀 B 欄＝情境 A；
    # 目前 stub 期落在三情境相同的年度、兩欄值相同，本次只改參照、數值不變。
    nc_cell = f"Val!$C${lab(V, '淨現金滾到評價日')}"
    RV["A1"] = (f"RevDCF — 反向 DCF：現價隱含什麼（v{VER} 起；個股 HTML 版面規格 v1.3）。一次只動一個驅動、其餘維持基準，反解到「現價」；全部為 Excel 公式（DCF 對各年營業利益與營收倍數為線性，用封閉解；WACC 用二分法）。"
                "本頁只讀 DCF、Val、In 頁，無任何頁引用本頁，不影響目標價")
    RV["A1"].font = BOLD
    RV["A2"] = ("讀法：DCF 部分以情境 B（基準）路徑反解「情境 B 的 DCF 價值推到 12 個月後＝現價」（與目標價同一時點口徑：評價日每股價值 ×（1＋股權成本）^年數 − 期間股利）；"
                "Comparable 部分反解「約一年後的前瞻 EPS（情境加權）× 倍數＝現價」。反解值超出合理範圍（例如營業利益率高於 100%）時照實列出，不外推。"
                + K["RV_NOTE"])
    r = 4
    RV.cell(r, 1, "A. DCF（情境 B 路徑）：支持現價所需的企業價值").font = BOLD; r += 1
    for j, h in enumerate(["項目", "值", "說明"], 1):
        c = RV.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    A = {}

    def kv(key, label, f, fmt, note=""):
        nonlocal r
        RV.cell(r, 1, label); RV.cell(r, 2, f).number_format = fmt
        if note: RV.cell(r, 3, note)
        A[key] = r; r += 1
    kv("px", "現價（新台幣）", "=px", "0.00")
    kv("v0", "支持現價所需的評價日每股價值（新台幣）", "=(px+dps_tgt)/(1+ke)^t_tgt", "0.00", "＝（現價＋期間股利）÷（1＋股權成本）^目標時點年數（DCF 頁每股價值推到 12 個月後的反算）")
    kv("nc", "淨現金滾到評價日（NT$B）", f"={nc_cell}", "#,##0.0", "Val 頁 0.1 節：淨現金與投資＋stub 期 FCFF − 已宣告股利")
    kv("sh", "評價用稀釋股數（十億股）", "=sh_v", "0.000")
    kv("evr", "支持現價所需的企業價值 EV（NT$B）", f"=B{r - 3}*B{r - 1}-B{r - 2}", "#,##0.0")
    kv("ev", "模型企業價值 EV（情境 B；NT$B）", f"=DCF!$C${ev}", "#,##0.0")
    kv("evx", "EV 需放大為模型的倍數", f"=B{A['evr']}/B{A['ev']}", "0.00")
    kv("v_b", "模型：情境 B 評價日每股價值（新台幣）", f"=DCF!$C${ps}", "0.00")
    r += 1
    yh = r
    for j, h in enumerate(["項目（情境 B）"] + [f"FY{y}" for y in range(2027, 2033)], 1):
        c = RV.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    Y = {}

    def yr(key, label, fn, fmt):
        nonlocal r
        RV.cell(r, 1, label)
        for i, dc in enumerate("CDEFGH"):
            c = RV.cell(r, 2 + i, fn(dc, "BCDEFG"[i])); c.number_format = fmt
        Y[key] = r; r += 1
    yr("rev", "營收（NT$B）", lambda dc, c: f"=DCF!{dc}{rv}", "#,##0.0")
    yr("ebit", "營業利益 EBIT（NT$B）", lambda dc, c: f"=DCF!{dc}{eb}", "#,##0.0")
    yr("m", "營業利益率", lambda dc, c: f"={c}{Y['ebit']}/{c}{Y['rev']}", "0.0%")
    yr("t", "稅率", lambda dc, c: f"=DCF!{dc}{tx}", "0.0%")
    yr("fr", "評價日後占該年度比例", lambda dc, c: f"=DCF!{dc}{fr}", "0.000")
    yr("df", "折現因子", lambda dc, c: f"=DCF!{dc}{df}", "0.0000")
    yr("tvf", "終值係數（只在最後一年：(1＋g)(1 − g ÷ RONIC) ÷ (WACC − g) × 終值折現因子）", lambda dc, c: (f"=(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)/(1+wacc)^DCF!$C${tvy}" if dc == "H" else "=0"), "0.0000")
    yr("k", "每 1 元營業利益對 EV 的貢獻（FY2027 錨點不動，記 0）", lambda dc, c: ("=0" if dc == "C" else f"=(1-{c}{Y['t']})*({c}{Y['fr']}*{c}{Y['df']}+{c}{Y['tvf']})"), "0.0000")
    yr("cf", "NOPAT＋折舊 − 資本支出（NT$B）", lambda dc, c: f"=DCF!{dc}{nop}+DCF!{dc}{da}-DCF!{dc}{cx}", "#,##0.0")
    yr("wc", "營運資金增加（NT$B）", lambda dc, c: f"=DCF!{dc}{wc}", "#,##0.0")
    yr("pv", "現值（NT$B，DCF 頁）", lambda dc, c: f"=DCF!{dc}{pv}", "#,##0.0")
    r += 1
    RV.cell(r, 1, "(a) 現價隱含的預測期營業利益率（FY2028–FY2032 統一一個營業利益率；營收、折舊、資本支出、營運資金不變）").font = BOLD; r += 1
    kv("S", "營收 × 貢獻係數合計（NT$B）", f"=SUMPRODUCT(C{Y['rev']}:G{Y['rev']},C{Y['k']}:G{Y['k']})", "#,##0.0")
    kv("E0", "與營業利益無關的 EV（NT$B）", f"=B{A['ev']}-SUMPRODUCT(C{Y['ebit']}:G{Y['ebit']},C{Y['k']}:G{Y['k']})", "#,##0.0")
    kv("m0", "模型：基準的等效營業利益率（FY2028–FY2032）", f"=(B{A['ev']}-B{A['E0']})/B{A['S']}", "0.0%", "＝以同一係數加權的模型營業利益率")
    kv("m1", "現價隱含的營業利益率", f"=(B{A['evr']}-B{A['E0']})/B{A['S']}", "0.0%")
    kv("m_chk", "判讀", f'=IF(B{A["m1"]}<=0,"現價低於營業利益率為零時的價值：現價甚至沒有給預測期獲利定價",IF(B{A["m1"]}>1,"超過 100%：單靠營業利益率無法支持現價",IF(B{A["m1"]}>MAX(D{Y["m"]}:G{Y["m"]}),"高於模型預測期任一年","在模型預測期範圍內")))', "@")
    r += 1
    RV.cell(r, 1, "(b) 現價隱含的營收規模（FY2028–FY2032 營收等比例放大；營業利益率、稅率、折舊、資本支出、營運資金比率不變）").font = BOLD; r += 1
    kv("a", "不隨營收倍數變動的 EV（NT$B）", f"=B{Y['pv']}+fc_wc*B{Y['rev']}*C{Y['fr']}*C{Y['df']}", "#,##0.0", "FY2027 現值＋FY2028 營運資金增加中屬 FY2027 營收的部分")
    kv("b", "隨營收倍數等比例變動的 EV（NT$B）",
       f"=SUMPRODUCT(C{Y['cf']}:G{Y['cf']},C{Y['fr']}:G{Y['fr']},C{Y['df']}:G{Y['df']})-fc_wc*C{Y['rev']}*C{Y['fr']}*C{Y['df']}"
       f"-SUMPRODUCT(D{Y['wc']}:G{Y['wc']},D{Y['fr']}:G{Y['fr']},D{Y['df']}:G{Y['df']})+DCF!H{nop}*G{Y['tvf']}", "#,##0.0")
    kv("ab_chk", "核對：前兩列合計 − 模型 EV（應為 0）", f"=B{A['a']}+B{A['b']}-B{A['ev']}", "0.000000")
    kv("s1", "現價隱含的營收倍數（模型＝1）", f"=(B{A['evr']}-B{A['a']})/B{A['b']}", "0.00")
    kv("rv1", "現價隱含的 FY2028 營收（NT$B）", f"=B{A['s1']}*C{Y['rev']}", "#,##0.0")
    kv("rv0", "模型：FY2028 營收（情境 B；NT$B）", f"=C{Y['rev']}", "#,##0.0")
    kv("g1", "現價隱含的 FY2028 營收年增率", f"=B{A['rv1']}/B{Y['rev']}-1", "0.0%")
    kv("g0", "模型：FY2028 營收年增率（情境 B）", f"=C{Y['rev']}/B{Y['rev']}-1", "0.0%")
    r += 1
    RV.cell(r, 1, "(c) 現價隱含的 WACC（各年自由現金流不變；永續期 RONIC＝WACC＋超額報酬差，同 DCF 頁；二分法 40 次）").font = BOLD; r += 1
    for j, h in enumerate(["次", "下界", "上界", "中點", "中點的評價日每股價值（新台幣）"], 1):
        c = RV.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1

    def val_at(w):
        return (f"(SUMPRODUCT(DCF!$C${fcf}:$H${fcf},DCF!$C${fr}:$H${fr},1/(1+{w})^DCF!$C${ty}:$H${ty})"
                f"+DCF!$H${nop}*(1+g_tv)*(1-g_tv/({w}+ronic_sp))/({w}-g_tv)/(1+{w})^DCF!$C${tvy}+$B${A['nc']})/sh_v")
    b0 = r
    for i in range(40):
        RV.cell(r, 1, i + 1)
        if i == 0:
            RV.cell(r, 2, "=g_tv+0.005"); RV.cell(r, 3, "=0.4")
        else:
            RV.cell(r, 2, f"=IF(E{r - 1}>$B${A['v0']},D{r - 1},B{r - 1})"); RV.cell(r, 3, f"=IF(E{r - 1}>$B${A['v0']},C{r - 1},D{r - 1})")
        RV.cell(r, 4, f"=(B{r}+C{r})/2"); RV.cell(r, 5, "=" + val_at(f"D{r}"))
        for c in (2, 3, 4): RV.cell(r, c).number_format = "0.0000%"
        RV.cell(r, 5).number_format = "0.00"
        r += 1
    kv("w1", "現價隱含的 WACC", f"=D{r - 1}", "0.00%", "搜尋區間：永續成長率＋0.5 個百分點～40%")
    kv("w0", "模型 WACC", "=wacc", "0.00%")
    kv("w_chk", "核對：以模型 WACC 代入同一公式 − DCF 頁情境 B 評價日每股價值（應為 0）", "=" + val_at("wacc") + f"-DCF!$C${ps}", "0.000000")
    kv("w_res", "核對：隱含 WACC 下的每股價值 − 支持現價所需值（新台幣，應接近 0）", f"=E{r - 4}-B{A['v0']}", "0.000000")
    r += 1
    RV.cell(r, 1, "B. Comparable：支持現價所需的倍數").font = BOLD; r += 1
    for j, h in enumerate(["項目", "現價隱含", "模型", "差距（現價隱含 ÷ 模型 − 1）"], 1):
        c = RV.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1

    def cmp(key, label, f_imp, f_mod, fmt):
        nonlocal r
        RV.cell(r, 1, label); RV.cell(r, 2, f_imp).number_format = fmt; RV.cell(r, 3, f_mod).number_format = fmt
        RV.cell(r, 4, f"=B{r}/C{r}-1").number_format = "+0.0%;-0.0%"
        A[key] = r; r += 1
    RV.cell(r, 1, "約一年後前瞻 EPS（情境加權；新台幣）"); RV.cell(r, 3, f"={feps}").number_format = "0.00"; A["feps"] = r; r += 1
    cmp("pe1", "只看 Comparable：支持現價所需的前瞻本益比（倍）", f"=px/{feps}", f"=tp_comp_adj/{feps}", "0.0")
    cmp("rc1", "只看 Comparable：所需的相對倍數係數（÷ 同業前瞻本益比中位數）", f"=B{A['pe1']}/{pmed}", f"={coef}", "0.00")
    cmp("pe2", "加權（DCF 不變）：支持現價所需的 Comparable 前瞻本益比（倍）", f"=(px-tp_w_dcf*{dcf_tp})/((1-tp_w_dcf)*{feps})", f"=tp_comp_adj/{feps}", "0.0")
    RV.cell(r, 1, "同業前瞻本益比中位數（倍）"); RV.cell(r, 3, f"={pmed}").number_format = "0.0"; A["pmed"] = r; r += 1
    r += 1
    RV.cell(r, 1, "C. 摘要（HTML 用；公式帶數字）").font = BOLD; r += 1
    RV.cell(r, 1, F(T("現金流折現法：以情境 B 的現金流與 "), 'TEXT(wacc,"0.0%")', T(" 的折現率，每股價值 "), f'TEXT(B{A["v_b"]},"0.00")',
                     T(" 元；要支持現價 "), 'TEXT(px,"0.00")', T(" 元，企業價值須"), f'IF(B{A["evx"]}<1,"縮小為","放大為")', T("模型的 "), f'TEXT(B{A["evx"]},"0.00")',
                     T(" 倍。單靠一個因素達成時，需要：折現率"), f'IF(B{A["w1"]}>B{A["w0"]},"升到 ","降到 ")', f'TEXT(B{A["w1"]},"0.0%")', T("；或 FY2028–FY2032 營收全面"), f'IF(B{A["s1"]}<1,"縮小為 ","放大為 ")',
                     f'TEXT(B{A["s1"]},"0.00")', T(" 倍（FY2028 營收 "), f'TEXT(B{A["rv1"]},"#,##0")', T(" 十億元，模型為 "), f'TEXT(B{A["rv0"]},"#,##0")', T("）；或營業利益率"),
                     f'IF(B{A["m1"]}<B{A["m0"]},"降到 ","提高到 ")', f'TEXT(B{A["m1"]},"0.0%")', T("（模型等效約 "), f'TEXT(B{A["m0"]},"0.0%")', T("，終值年權重大）。"),
                     f'IF(B{A["m1"]}<=0,"現價低於預測期獲利為零時的價值。","")'))
    A["sum_dcf"] = r; r += 1
    RV.cell(r, 1, F(T("同業比較法：現價 "), 'TEXT(px,"0.00")', T(" 元相當於約一年後前瞻 EPS 的 "), f'TEXT(B{A["pe1"]},"0.0")',
                     T(" 倍，"), f'IF(B{A["pe1"]}<{pmed},"低於","高於")', T("同業中位數 "), f'TEXT({pmed},"0.0")', T(" 倍；模型採用 "), f'TEXT(C{A["pe1"]},"0.0")',
                     T(f" 倍（同業中位數 × {K['cn']}過去十年相對同業的倍數比 "), f'TEXT({coef},"0.00")', T(f"）。換言之，市場目前給{K['cn']}的倍數是同業的 "),
                     f'TEXT(B{A["rc1"]},"0.00")', T(" 倍，歷史相對倍數比為 "), f'TEXT({coef},"0.00")', T("。")))
    A["sum_cmp"] = r; r += 1
    RV.column_dimensions["A"].width = 70; RV.column_dimensions["B"].width = 14; RV.column_dimensions["C"].width = 14
    for c in "DEFG": RV.column_dimensions[c].width = 14
    A["yh"] = yh; A["bis0"] = b0
    A.update({f"y_{k}": v for k, v in Y.items()})
    return A


def val_g(wb):
    V = wb["Val"]
    r = V.max_row + 2
    V.cell(r, 1, f"0.7 四個目標價並列（v{VER} 新增；個股 HTML 版面規格 v1.3 G 節；只引用本頁既有列，不回饋計算）").font = BOLD; g0 = r; r += 1
    for j, h in enumerate(["項目", "目標價（NT$）", "相對現價", "說明"], 1):
        c = V.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    cons = lab(V, "市場共識目標價", exact=True)
    r_dcf_ = lab(V, "DCF 目標價（情境加權）"); r_cmp0_ = lab(V, "Comparable 目標價（市場主流同業法）"); r_tpw_ = lab(V, "目標價（DCF 與 Comparable 加權）")
    items = [("DCF 目標價（情境加權；進加權）", f"=$B${r_dcf_}", "單純 DCF：三情境無槓桿自由現金流折現，價值推到 12 個月後，依情境權重加權"),
             ("Comparable 目標價（相對倍數調整後；進加權）", "=tp_comp_adj", K["COMP_NOTE"]),
             ("Comparable 目標價（市場主流同業法，未調整；不進加權）", f"=$B${r_cmp0_}", "同業前瞻 P/E 中位數 × 約一年後前瞻 EPS，未做相對倍數調整"),
             ("加權目標價（橫幅主值）", f"=$B${r_tpw_}", "DCF 與 Comparable（調整後）依 DCF 權重加權；投資建議依它的上檔空間判定"),
             ("市場共識目標價", "=cons_tp", f"=Val!E{cons}")]
    for k, (a, f, d) in enumerate(items):
        V.cell(r, 1, a); V.cell(r, 2, f).number_format = "#,##0.00"; V.cell(r, 3, f"=B{r}/px-1").number_format = "+0.0%;-0.0%"; V.cell(r, 4, d); r += 1
    V.cell(r, 1, K["PXL"]); V.cell(r, 2, "=px").number_format = "#,##0.00"; V.cell(r, 4, "Yahoo Finance 日線收盤（In 頁 px）"); r += 1
    return g0


# ---------- Sens：業務主因快照與加權目標價相對基準 ----------
CASES = [  # (白話標籤, ACCTON_OVR 設定, 鍵)
    ("斷料一季，之後完全恢復", "cut_27=@0.25", "cut1"),
    ("斷料兩季，之後完全恢復", "cut_27=@0.5", "cut2"),
    ("斷料一季，之後永久少一成份額", "cut_27=@0.25;cut_sh=@0.1", "cut1s10"),
    ("斷料一季，之後永久少兩成份額", "cut_27=@0.25;cut_sh=@0.2", "cut1s20"),
    ("斷料兩季，之後永久少兩成份額", "cut_27=@0.5;cut_sh=@0.2", "cut2s20"),
    ("份額長期走低案（交換器與 Trainium 都是）", "rel_27=lo;rel_28=lo;rel_29=lo;nrel_27=lo;nrel_28=lo;nrel_29=lo", "cutlong"),
    ("非 NVIDIA scale-up 市場改和 scale-out 同步成長", "su_k=@0", "susync"),
    ("Trainium 與非 NVIDIA scale-up 改用非 NVIDIA 平台係數", "asic_k=@1", "asic"),
    ("三個情境 2028 年起都不打折", "um28_B=@1;um29_B=@1;um28_C=@1;um29_C=@1", "nodisc"),
    ("第四季毛利率停在第三季的 17.6%", "q4_gm=lo", "gm176"),
    ("廣達共識每股盈餘上修一成", "peer_q=x1.1", "qhi"),
    ("廣達共識每股盈餘下修一成", "peer_q=x0.9", "qlo"),
    ("情境權重改 25%／50%／25%", "tp_wA=@0.25;tp_wC=@0.25", "w25"),
]
BIZ = K['BIZ']   # (白話標籤, 低案設定, 高案設定, 鍵)；設定＝{ENV}_OVR 覆寫的 In 輸入（lo／hi 取 In 頁敏感度低／高欄；x＝基準 × 倍數；mf＝引擎 AI 部署係數）
TOR_LABEL = {"WACC ±1pt": "折現率 WACC 低一個百分點／高一個百分點", "β 低／高": "β（風險係數）取低／高", "ERP 低／高": "股權風險溢酬 4%／6%",
             "永續成長率": "永續成長率低一個百分點／上限", "RONIC": "永續期新投資報酬率提高（只有高）", "資本支出 ÷ 營收": "資本支出占營收 −1／＋1 個百分點",
             "營運資金 ÷ 營收": "營運資金占營收 −5%／5%", "淨現金不含權益投資": "淨現金不含權益投資（只有低）", "終值改用 FCFF": "終值改用 FCFF ×（1＋g）替代法（只有高）",
             "美元口徑折現": "改用美元口徑折現（只有低）", "DCF 權重": "DCF 權重 0.3／0.7"}


def cases_post(wb, here):
    """讀法與事件試算（整本重算快照；每週換價的快照步驟會一起重跑）。放在 Sens 頁最後；相對現價與評等是公式。"""
    SE = wb["Sens"]; f = os.path.join(here, "sens.json")
    S = json.load(open(f, encoding="utf-8")) if os.path.exists(f) else {}
    r = SE.max_row + 3; tpc = f"Val!$B${lab(wb['Val'], '目標價（DCF 與 Comparable 加權）')}"
    SE.cell(r, 1, "讀法與事件試算（整本重算；一次換一種讀法或事件，不進目標價）").font = BOLD; r += 1
    for j, h in enumerate(["試算", "設定（In 輸入；@＝直接給值）", "加權目標價", "相對現價", "照評等規則", "DCF 目標價", "快照狀態"], 1):
        c = SE.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    for lab_, ovr, key in CASES:
        SE.cell(r, 1, lab_); SE.cell(r, 2, ovr); e = S.get("cases", {}).get(key)
        if e:
            SE[f"C{r}"] = e["tp"]; SE[f"F{r}"] = e["dcf"]
            for c in "CF": SE[f"{c}{r}"].number_format = "#,##0.00"; SE[f"{c}{r}"].font = BLUE
            SE[f"D{r}"] = f"=C{r}/px-1"; SE[f"D{r}"].number_format = "+0.0%;-0.0%"
            SE[f"E{r}"] = f'=IF(D{r}>0.5,"強力買進",IF(D{r}>0.25,"買進",IF(D{r}>=-0.25,"中立",IF(D{r}>=-0.5,"放空","強力放空"))))'
        SE[f"G{r}"] = f'=IF(ABS({tpc}-{S.get("_base", {}).get("tp", 0)!r})<=1E-6*ABS({tpc}),"CURRENT","STALE")'; r += 1


def sens_post(wb, here):
    SE = wb["Sens"]; V = wb["Val"]
    f = os.path.join(here, "sens.json")
    S = json.load(open(f, encoding="utf-8")) if os.path.exists(f) else None
    if S is None:
        assert os.environ.get(K["ENV"] + "_OVR") or os.environ.get(K["ENV"] + "_NOSENS"), f"{K['folder']}/sens.json 不存在：先跑 python3 {K['folder']}/sens_{K['folder']}.py"
    r = SE.max_row + 3
    SE.cell(r, 1, f"目標價敏感度：業務主因（v{VER} 新增；每個案例以 {K['ENV']}_OVR 把 In 頁輸入改為敏感度低／高值後整本重建、LibreOffice 重算，讀加權目標價；{K['folder']}/sens_{K['folder']}.py → {K['folder']}/sens.json）").font = BOLD
    t0 = r; r += 1
    for j, h in enumerate(["案例", "設定（In 輸入）", "低：加權目標價", "低：相對基準", "高：加權目標價", "高：相對基準", "基準加權目標價", "快照狀態"], 1):
        c = SE.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    tpc = f"Val!$B${lab(V, '目標價（DCF 與 Comparable 加權）')}"
    rows = {}
    for lab_, lo, hi, key in BIZ:
        SE.cell(r, 1, lab_); SE.cell(r, 2, f"低：{lo}；高：{hi}（lo／hi＝In 頁敏感度低／高欄；x＝基準 × 倍數）")
        e = (S or {}).get("biz", {}).get(key)
        if e:
            for col, side in (("C", "低"), ("E", "高")):
                if side in e:
                    SE[f"{col}{r}"] = e[side]["tp"]; SE[f"{col}{r}"].number_format = "#,##0.00"; SE[f"{col}{r}"].font = BLUE
                    SE[f"{chr(ord(col) + 1)}{r}"] = f"={col}{r}/G{r}-1"; SE[f"{chr(ord(col) + 1)}{r}"].number_format = "+0.0%;-0.0%"
        SE[f"G{r}"] = f"={tpc}"; SE[f"G{r}"].number_format = "#,##0.00"
        SE[f"H{r}"] = f'=IF(ABS(G{r}-{(S or {}).get("_base", {}).get("tp", 0)!r})<=1E-6*ABS(G{r}),"CURRENT","STALE")'
        rows[key] = r; r += 1
    SE.cell(r, 1, (f"快照狀態：快照基準加權目標價與本頁即時值相同為 CURRENT；改 In 頁輸入或模型後須重跑 python3 {K['folder']}/sens_{K['folder']}.py，再正式建置。"
                   "每個案例只改該列輸入，其他輸入維持基準；三情境與 DCF、Comparable 整本重算。")); r += 2
    # 加權目標價相對基準（HTML 敏感度主圖用）
    SE.cell(r, 1, "加權目標價相對基準（HTML 敏感度主圖用；v" + VER + " 起，版面規格 v1.3 H 節；只引用上方「業務主因」與「目標價參數」兩表，白話標籤，不回饋計算）").font = BOLD; tt = r; r += 1
    for j, h in enumerate(["案例（白話）", "低案：加權目標價相對基準", "高案：加權目標價相對基準", "來源列"], 1):
        c = SE.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    for lab_, lo, hi, key in BIZ:
        sr = rows[key]
        SE.cell(r, 1, lab_)
        for col, scol in ((2, "D"), (3, "F")):
            if SE[f"{scol}{sr}"].value is not None:
                SE.cell(r, col, f"=Sens!{scol}{sr}").number_format = "+0.0%;-0.0%"
        SE.cell(r, 4, f"Sens!A{sr}"); r += 1
    tp0 = lab(SE, "目標價參數敏感度"); hr = lab(SE, "參數", tp0, exact=True); q = hr + 1
    while SE.cell(q, 1).value and not str(SE.cell(q, 1).value).startswith("檢查"):
        t = str(SE.cell(q, 1).value)
        labl = next((v for k, v in TOR_LABEL.items() if t.startswith(k)), t)
        assert not re.search(r"(?<![A-Za-z0-9])[A-Za-z][A-Za-z0-9]*_[A-Za-z0-9_]+", labl), labl
        SE.cell(r, 1, labl)
        for col, scol in ((2, "D"), (3, "F")):
            v = SE[f"{scol}{q}"].value
            if v is None or v == "—": continue
            SE.cell(r, col, f"=Sens!{scol}{q}").number_format = "+0.0%;-0.0%"
        SE.cell(r, 4, f"Sens!A{q}"); r += 1; q += 1
    return tt



# ---------- README：v1.3 展示層白話列 ----------
def readme13(wb, SIL, PLA, RVA, coord_rows):
    RD = wb["README"]; V = wb["Val"]; SE = wb["Sens"]; RC = wb["Recon"]; D = wb["DCF"]; P = wb["PL"]
    vb = lambda p, **k: f"Val!B{lab(V, p, **k)}"
    TPW, UP, REC = vb("目標價（DCF 與 Comparable 加權）"), vb("上檔空間：加權目標價"), vb("投資建議")
    DCF, CMP, CMP0, PX = vb("DCF 目標價（情境加權）"), vb("Comparable 目標價（相對倍數調整後）"), vb("Comparable 目標價（市場主流同業法）"), vb("現價（")
    NTM12 = f"Val!B{lab(V, '現價 ÷ 未來 12 月 EPS')}"
    sv = lambda p, c: f"Sens!{c}{lab(SE, p)}"
    xt = lab(P, "三情境延伸到 FY2032")
    epsx = lambda s: f"PL!F{lab(P, 'EPS（延伸表）', lab(P, '情境 ' + s, xt, exact=True), exact=True)}"
    rc_ = lambda p: lab(RC, p)
    r = RD.max_row + 2
    RD.cell(r, 1, f"v1.3 展示層（v{VER} 起；個股 HTML 版面規格 v1.3：橫幅 ≤200 字、重點觀察 ≤5 點 ≤750 字；公式帶數字；原展示層各列保留）").font = BOLD
    r0 = r; r += 1
    M = {}

    def put(key, f):
        nonlocal r
        RD.cell(r, 1, f); M[key] = r; r += 1
    e27 = f"Recon!F{rc_('FY2027 EPS vs 共識')}"; e28b = f"Recon!F{rc_('FY2028 EPS vs 共識')}"
    put("hero", F(f'{REC}', T("：加權目標價 "), f'TEXT({TPW},"0")', T(" 元，比現價 "), f'TEXT({PX},"0")', T(" 元高 "), f'TEXT({UP},"0%")',
                  T("；DCF "), f'TEXT({DCF},"0")', T(" 元與 Comparable（相對倍數調整後）"), f'TEXT({CMP},"0")', T(" 元各占一半。FY2027 盈餘比法人高 "), f'TEXT({e27},"0%")',
                  T("；上檔靠兩件事：樂觀情境（2028 年 AI 建置不放慢）與智邦長期高於同業的本益比。沒有計入出口管制斷料。")))
    put("rec", F(T("投資建議依加權目標價相對現價的上檔空間判定：大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、低於 −50% 強力放空。目前上檔空間 "),
                 f'TEXT({UP},"+0.0%;-0.0%")', T("，投資建議 "), f'{REC}', T("。")))
    put("o1", F(T("1｜目標價 "), f'TEXT({TPW},"0")', T(" 元、上檔 "), f'TEXT({UP},"0%")', T("：DCF "), f'TEXT({DCF},"0")', T(" 元、Comparable（調整後）"), f'TEXT({CMP},"0")',
                T(" 元各占一半；現價只有本模型未來 12 個月 EPS 的 "), f'TEXT({NTM12},"0.0")', T(" 倍。只看市場主流同業法的 Comparable 為 "), f'TEXT({CMP0},"0")', T(" 元。")))
    put("o2", F(T("2｜白牌交換器份額是最大的單一假設：份額相對值降到 0.80／0.70／0.65 時 FY2028 EPS "), f'TEXT({sv("白牌份額流失（低）", "L")},"+0%;-0%")',
                T("；AI 交換器市場 ×0.8 時 "), f'TEXT({sv("AI 交換器市場 ×0.8", "L")},"+0%;-0%")', T("。份額由 FY2026 營收拆分反推（網路應用產品占比與交換器的 AI 比例為假設），每季須以法說的產品別比例檢查。")))
    put("o3", F(T("3｜三情境從 FY2028 才分開：FY2028 EPS 樂觀、基準、保守約 "), f'TEXT({epsx("A")},"0")', T("、"), f'TEXT({epsx("B")},"0")', T("、"), f'TEXT({epsx("C")},"0")',
                T(" 元；基準比法人共識 "), f'TEXT({e28b},"+0%;-0%")', T("。FY2027 三情境相同，比法人高 "), f'TEXT({e27},"0%")', T("。")))
    put("o4", F(T("4｜DCF 為標準版（無槓桿自由現金流折現）：折現率 "), 'TEXT(wacc,"0.0%")', T("、永續成長率 "), 'TEXT(g_tv,"0.00%")', T("，終值現值占情境 B 企業價值 "),
                f'TEXT(DCF!C{lab(D, "終值現值占 EV", lab(D, "情境 B（基準）"))},"0%")', T("；折現率低／高一個百分點時加權目標價 "), f'TEXT({sv("WACC ±1pt", "D")},"+0%;-0%")', T("／"),
                f'TEXT({sv("WACC ±1pt", "F")},"+0%;-0%")', T("。")))
    if coord_rows:
        CR = coord_rows
        put("o5", F(T("5｜對帳中：Siliconomics 標示 CY"), 'Coord!B' + str(CR["yrs"]), T(" 對帳中；另一側讀數（Wattonomics 換算的部署量）目標價 "), f'TEXT(Coord!C{CR["tp"]},"0")', T(" 元（"), f'Coord!C{CR["rec"]}', T("），現行 "),
                    f'TEXT(Coord!B{CR["tp"]},"0")', T(" 元（"), f'Coord!B{CR["rec"]}', T("）；個股不裁決。公司實績（月營收）對層級：份額同源校準，無可比實績。")))
    else:
        put("o5", "5｜本次建置不含 Coord 頁（三層協調兩讀數快照重建用）。")
    rb_ = lab(P, K["PLB"]); pr = lambda p: lab(P, p, rb_, exact=True)
    put("drv", F(T("分部營收怎麼推導（情境 B）：AI 交換器營收＝AI 乙太網路交換器市場（scale-out 交換器 × 乙太網路占比＋非 NVIDIA scale-up 交換匣）× 白牌占比 × 智邦有效份額 × 匯率；"
                   "FY2027 為 "), f'TEXT(PL!E{pr("AI 交換器營收")},"#,##0")', T(" 十億元。網路應用產品（Trainium 加速卡等）＝Trainium 顆數 × 每顆營收（FY2026 校準）× 相對值；FY2027 為 "),
                 f'TEXT(PL!E{pr("網路應用產品營收")},"#,##0")', T(" 十億元。非 AI 由 FY2026 錨點乘成長率；FY2027 為 "), f'TEXT(PL!E{pr("非 AI 營收")},"#,##0")',
                 T(" 十億元。三者相加＝合併營收 "), f'TEXT(PL!E{PLA["R"]["rev"]},"#,##0")', T(" 十億元。")))
    put("ver", "v0.4.8（2026-11-21）：現價與同業報價改 2026-11-20 收盤（工作單 px1120）。現價 1,520 → 1,230；同業前瞻 P/E 中位數 12.80 → 10.88；加權目標價 2,243.78 → 2,064.45；上檔空間 +47.6%（買進）→ +67.8%（強力買進）。共識 EPS 與營運假設不變。")
    put("ver_prev", F(T(VER47 + VER46 + "v0.4.5（2026-11-15）：版面規格 v1.3 全面改版（章節順序、橫幅 ≤200 字、重點觀察 ≤5 點、標準損益表 FY2023A–FY2031E、反向 DCF 頁、四個目標價與現價圖、敏感度改加權目標價相對基準低案／高案主圖）；"
                 "三層協調：Coord 頁並列兩讀數目標價，並新增 C0（實績）：2026 年 1–10 月月營收對層級隱含值，列兩讀數但不判定（層級份額與每顆營收由本模型錨點校準，無可比實績）；同源列標「讀取層級（同源，不判定）」。"
                 "xlsx 只新增 Hist、RevDCF、Coord 頁與各頁末新增區塊，既有數值、加權目標價與投資建議不變。"
                 "舊 README 內文（下方各節）與 v0.4.4 沿革節的數字早於 Siliconomics v0.19 全下游重建，與現行不符；現行值以 Val 頁與本展示層為準。")))
    return M


# ---------- Coord：C0（實績）——公司實績 vs 層級隱含值（規則 v1.4.2 C0 第 2 點；v0.4.5 新增） ----------
YH = "https://tw.stock.yahoo.com/quote/2345.TW/revenue"
TN10 = "https://finance.technews.tw/2026/11/06/accton-2345-202610-financial-report/"
MONTHS = [   # (月份, 營收 NT$B＝公告仟元 ÷ 1e6, 來源網址, 說明)
    ("2026-01", 21.527345, YH, "1 月營收 21,527,345 仟元（月增 −17.37%、年增 71.87%）"),
    ("2026-02", 23.582573, YH, "2 月營收 23,582,573 仟元"),
    ("2026-03", 25.010823, YH, "3 月營收 25,010,823 仟元"),
    ("2026-04", 27.360301, YH, "4 月營收 27,360,301 仟元"),
    ("2026-05", 28.622864, YH, "5 月營收 28,622,864 仟元"),
    ("2026-06", 39.554529, YH, "6 月營收 39,554,529 仟元（月增 38.19%）"),
    ("2026-07", 39.472637, YH, "7 月營收 39,472,637 仟元"),
    ("2026-08", 40.872511, YH, "8 月營收 40,872,511 仟元"),
    ("2026-09", 40.398562, YH, "9 月營收 40,398,562 仟元"),
    ("2026-10", 44.663, TN10, "10 月營收 446.63 億元，月增 10.6%、年增 91.2%；前 10 月累計 3,310.65 億元、年增 65.8%（TechNews 2026-11-06）"),
]
VERIF = "Verified（公司月營收公告；經 Yahoo 股市、TechNews 轉載，MOPS 原文未直接讀取）"


def srcname(u):
    return "Yahoo 股市營收頁（公司月營收公告彙整）" if "yahoo" in u else "TechNews 月營收報導（內文已讀）"


def c0_actuals(wb, C, r, lay, SIL):
    out = {"sec": r}
    C.cell(r, 1, "4. C0（實績）：公司實績 vs 層級隱含值（規則 v1.4.2 C0 第 2 點；v0.4.5 新增）。結論：無可比實績（層級值同源）——層級沒有智邦份額的獨立來源，白牌份額與每顆 Trainium 營收由本模型 FY2026 錨點校準；下表只作參考，不判定、不計對帳中").font = BOLD; r += 1
    C.cell(r, 1, ("方法：公司實績側＝公司月營收（法定揭露；合併營收）。智邦未揭露 AI 營收金額（只在法說給產品別比例），所以比合併營收。"
                  "層級側＝白牌 AI 乙太網路交換器市場（markets/network 市場層 × 乙太網路占比 × 白牌占比，CY2026）× 智邦白牌有效份額 × 匯率＋Trainium 顆數（市場層，與 Siliconomics 相同）× 每顆智邦營收＋非 AI 營收＝CY2026 全年隱含合併營收。"
                  "主讀數＝2026 年已公布月份（1–10 月）累計 vs 層級 CY2026 × 已公布月數 ÷ 12（線性時差近似，Derived）；第二讀數＝最近已公布一季（3Q26，7–9 月）× 4 vs 層級 CY2026。"
                  "成長年主讀數偏低；最近一季落在年度後半，第二讀數偏高（3Q 月營收已高於全年平均速率）。"))
    r += 1
    C.cell(r, 1, ("為什麼不判定：智邦的白牌有效份額（＝AI 交換器營收 ÷ 匯率 ÷ 白牌市場）與每顆 Trainium 營收都由本模型 FY2026 錨點反推，非 AI 營收也來自本模型，所以層級全年隱含值恆等於錨點營收（見下方核對列），"
                  "市場層的交換器市場、Trainium 顆數與匯率在比式中消去；本表不檢驗市場層，也不得讀成層級獲得獨立驗證。"
                  "本表實際檢驗的是錨點：(a) 1–10 月累計占錨點全年的比例；(b) 錨點隱含 11–12 月月均營收對 10 月實績；(c) 3Q26 月營收合計與財報單季營收（公開資訊觀測站 t164sb04，應為 0）。"
                  "v0.4.6 起 3Q26 財報獲利（毛利、營業利益、淨利、EPS）已滾入錨點（Q 頁）；層級沒有獲利量，不比對。"))
    r += 1
    for j, h in enumerate(["項目", "主讀數（1–10 月累計）", "第二讀數（3Q26 × 4）", "單位與口徑", "來源與證據等級", "出處網址（只在 xlsx）"], 1):
        c = C.cell(r, j, h); c.font = BOLD; c.fill = HDR
    out["head"] = r; r += 1
    C.cell(r, 1, "4.1 公司實績：月營收（NT$B；Excel 儲存格單位十億新台幣）").font = BOLD; r += 1
    m0 = r
    for mo, v, src, note in MONTHS:
        C.cell(r, 1, f"　{mo} 月營收"); C[f"B{r}"] = v; C[f"B{r}"].font = BLUE; C[f"B{r}"].number_format = "#,##0.000"
        C.cell(r, 4, "NT$B；合併營收（公司月營收公告）；" + note); C.cell(r, 5, VERIF + "；出處：" + srcname(src)); C.cell(r, 6, src)
        r += 1
    m1 = r - 1
    out["m0"], out["m1"] = m0, m1
    C.cell(r, 1, "　2026-01～2026-10 累計（主讀數用）"); C[f"B{r}"] = f"=SUM(B{m0}:B{m1})"; C[f"B{r}"].number_format = "#,##0.000"
    C.cell(r, 4, "NT$B；公司公布前 10 月累計 3,310.65 億元（TechNews 內文）"); C.cell(r, 5, "Verified（加總）"); cum = r; r += 1
    C.cell(r, 1, "　3Q26（7–9 月）合計（第二讀數用）"); C[f"B{r}"] = f"=SUM(B{m0+6}:B{m0+8})"; C[f"B{r}"].number_format = "#,##0.000"
    C.cell(r, 4, "NT$B；月營收加總"); C.cell(r, 5, "Verified（加總）"); q3 = r; r += 1
    C.cell(r, 1, "　核對：1–3 月合計 − 1Q26 營收（Q 頁）"); C[f"B{r}"] = f"=SUM(B{m0}:B{m0+2})-Q!C4"; C[f"B{r}"].number_format = "0.000"
    C.cell(r, 4, "NT$B；應約為 0（容許 ±0.01）"); C.cell(r, 5, "核對列"); ck1 = r; r += 1
    C.cell(r, 1, "　核對：4–6 月合計 − 2Q26 營收（Q 頁）"); C[f"B{r}"] = f"=SUM(B{m0+3}:B{m0+5})-Q!D4"; C[f"B{r}"].number_format = "0.000"
    C.cell(r, 4, "NT$B；應約為 0（容許 ±0.01）"); C.cell(r, 5, "核對列"); ck2 = r; r += 1
    C.cell(r, 1, "　核對：1–10 月合計 − 公司公布前 10 月累計 331.065（3,310.65 億元）"); C[f"B{r}"] = f"=B{cum}-331.065"; C[f"B{r}"].number_format = "0.000"
    C.cell(r, 4, "NT$B；應約為 0（容許 ±0.01）"); C.cell(r, 5, "核對列（出處：TechNews 10 月營收報導）"); C.cell(r, 6, TN10); ck3 = r; r += 1
    C.cell(r, 1, "　核對：3Q26 合計 − 3Q26 營收輸入（In 頁 3Q 營收）"); C[f"B{r}"] = f"=B{q3}-q3_rev"; C[f"B{r}"].number_format = "0.000"
    C.cell(r, 4, "NT$B；應約為 0（In 頁 q3_rev＝公開資訊觀測站 t164sb04 3Q26 營業收入 120,743,710 千元）"); C.cell(r, 5, "核對列"); ck4 = r; r += 1
    out["cum"], out["q3"] = cum, q3
    C.cell(r, 1, "4.2 口徑換算參數（本表比合併營收，不需換算比例；以下為參考）").font = BOLD; r += 1
    C.cell(r, 1, "　參考：本模型 FY2026 錨點的 AI（交換器＋網路應用產品）占營收"); C[f"B{r}"] = f"=PL!D{lay['aish']}"; C[f"B{r}"].number_format = "0.0%"
    C.cell(r, 4, "本模型錨點的拆分（網路應用產品占比 50% 為 Assumed，交換器的 AI 比例由 FY2025 推）；公司未揭露 AI 營收金額"); C.cell(r, 5, "Derived／Assumed"); ratio_md = r; r += 1
    C.cell(r, 1, "4.3 對帳（實績側 vs 層級隱含）").font = BOLD; r += 1

    def row2(label, fb, fc, fmt, unit, src, bold=False):
        nonlocal r
        C.cell(r, 1, label)
        C[f"B{r}"] = fb; C[f"C{r}"] = fc
        for c in "BC": C[f"{c}{r}"].number_format = fmt
        C.cell(r, 4, unit); C.cell(r, 5, src)
        if bold:
            for c in "ABC": C[f"{c}{r}"].font = BOLD
        r += 1; return r - 1
    a_rev = row2("　公司實績：合併營收（主：1–10 月累計；第二：3Q26 × 4）", f"=B{cum}", f"=B{q3}*4", "#,##0.0", "NT$B；合併營收；主讀數為 10 個月累計、第二讀數為年化", VERIF, True)
    l_wm = row2("　層級：白牌 AI 乙太網路交換器市場 CY2026", f"=PL!D{lay['wmk']}", f"=PL!D{lay['wmk']}", "#,##0.00", "US$B；markets/network 市場層 × 乙太網路占比 × 白牌占比（後兩者為本模型 Assumed）", "markets/network v0.2.3；Derived／Assumed")
    l_sh = row2("　× 智邦白牌有效份額（FY2026 校準）", f"=PL!D{lay['sh0']}", f"=PL!D{lay['sh0']}", "0.0%", "＝本模型錨點 AI 交換器營收 ÷ 匯率 ÷ 白牌市場（同源）", "Derived（由本模型 FY2026 錨點校準）")
    l_fx = row2("　× 匯率（新台幣 ÷ 美元；In 頁 fx）", "=fx", "=fx", "0.0", "NT$/US$", f"Siliconomics {SIL.VERSION}（匯率基準值）")
    l_sw = row2("　＝ 層級隱含 AI 交換器營收", f"=B{l_wm}*B{l_sh}*B{l_fx}", f"=C{l_wm}*C{l_sh}*C{l_fx}", "#,##0.0", "NT$B；全年", "Derived")
    l_tr = row2("　層級：Trainium 顆數 CY2026", f"=PL!D{lay['trn']}", f"=PL!D{lay['trn']}", "0.00", "百萬顆；市場層，與 Siliconomics 相同（見下方讀取層級）", f"markets/network 成品＝Siliconomics {SIL.VERSION}；Assumed")
    l_vp = row2("　× 每顆 Trainium 的智邦營收（FY2026 校準）", f"=PL!D{lay['vpc0']}", f"=PL!D{lay['vpc0']}", "#,##0.0", "千新台幣／顆＝錨點網路應用產品營收 ÷ 顆數（同源）", "Derived（由本模型 FY2026 錨點校準）")
    l_np = row2("　＝ 層級隱含網路應用產品營收", f"=B{l_tr}*B{l_vp}", f"=C{l_tr}*C{l_vp}", "#,##0.0", "NT$B；全年", "Derived")
    l_na = row2("　＋ 非 AI 營收（本模型 FY2026）", f"=PL!D{lay['nai']}", f"=PL!D{lay['nai']}", "#,##0.0", "NT$B；FY2025 依公司揭露比例推得 × 成長率（層級無此量）", "Derived／Assumed（本模型）")
    l_fy = row2("　＝ 層級隱含 CY2026 全年合併營收", f"=B{l_sw}+B{l_np}+B{l_na}", f"=C{l_sw}+C{l_np}+C{l_na}", "#,##0.0", "NT$B；全年", "Derived", True)
    l_tf = row2("　× 期間係數（主：已公布月數 ÷ 12；第二：1）", f"=COUNT(B{m0}:B{m1})/12", "=1", "0.000", "線性時差近似（層級值為日曆年）", "Derived")
    l_pd = row2("　＝ 層級側同期隱含合併營收", f"=B{l_fy}*B{l_tf}", f"=C{l_fy}*C{l_tf}", "#,##0.0", "NT$B", "Derived", True)
    out["fy"] = l_fy
    C.cell(r, 1, "　差距（實績側 ÷ 層級側 − 1）"); C[f"B{r}"] = f"=B{a_rev}/B{l_pd}-1"; C[f"C{r}"] = f"=C{a_rev}/C{l_pd}-1"
    for c in "BC": C[f"{c}{r}"].number_format = "+0.0%;-0.0%"; C[f"{c}{r}"].font = BOLD
    C.cell(r, 4, "正值＝公司實績高於層級隱含"); out["d"] = r; d = r; r += 1
    C.cell(r, 1, "　判定：無可比實績（層級值同源）——份額與每顆營收同源校準，本表不檢驗市場層；參考（同源校準），不判定、不計對帳中")
    C[f"B{r}"] = "無可比實績（不判定）"; C[f"B{r}"].font = BOLD
    C.cell(r, 4, "缺獨立的智邦白牌份額、AI 營收金額揭露（規則 v1.4.2：沒有可比實績時不以同源值補位）"); C.cell(r, 5, "規則 v1.4.2 C0 第 2 點、工作單 20261114"); out["judge"] = r; r += 1
    C.cell(r, 1, "　參考：兩讀數是否都在 ±15% 內（僅描述，不構成判定）"); C[f"B{r}"] = f'=IF(AND(ABS(B{d})<=0.15,ABS(C{d})<=0.15),"都在 ±15% 內","有讀數超過 ±15%")'
    C.cell(r, 4, "描述用；層級側恆等於錨點營收（見下方核對列）；第二讀數落在年度後半，成長年偏高"); out["ref_in"] = r; r += 1
    C.cell(r, 1, "　核對：層級隱含 CY2026 全年合併營收 − 本模型 FY2026 錨點營收（Q 頁；應為 0）"); C[f"B{r}"] = f"=B{l_fy}-a26_rev"; C[f"B{r}"].number_format = "0.000000"
    C.cell(r, 4, "NT$B；為 0＝層級隱含值與本模型錨點同源（市場、顆數與匯率消去）"); C.cell(r, 5, "核對列"); out["ck_same"] = r; r += 1
    C.cell(r, 1, "　實際檢驗 (a)：1–10 月累計 ÷ 本模型 FY2026 營收錨點（Q 頁）"); C[f"B{r}"] = f"=B{cum}/a26_rev"; C[f"B{r}"].number_format = "0.0%"
    C.cell(r, 4, "NT$B 比；錨點全年中已實現的比例（10 個月線性＝83.3%）"); C.cell(r, 5, "Derived"); out["ref_a"] = r; r += 1
    C.cell(r, 1, "　實際檢驗 (b)：錨點隱含 11–12 月月均營收 ÷ 10 月實績 − 1"); C[f"B{r}"] = f"=(a26_rev-B{cum})/2/B{m1}-1"; C[f"B{r}"].number_format = "+0.0%;-0.0%"
    C.cell(r, 4, "NT$B 比；錨點＝1Q–3Q 財報實績＋4Q 估計（v0.5：10、11 月實績＋12 月取兩月平均）；正值＝錨點 11–12 月月均高於 10 月實績")
    C.cell(r, 5, "Derived"); out["ref_b"] = r; r += 1
    C.cell(r, 1, "　實際檢驗 (c)：3Q26 月營收合計 − 錨點 3Q 營收（財報單季，Q 頁；NT$B）"); C[f"B{r}"] = f"=B{q3}-Q!E4"; C[f"B{r}"].number_format = "+0.000;-0.000"
    C.cell(r, 4, "NT$B；月營收自結數與財報單季營收同值；3Q 獲利實績已滾入錨點（v0.4.6）"); C.cell(r, 5, "Derived"); out["ref_c"] = r; r += 1
    out["ck"] = (ck1, ck2, ck3, ck4); out["end"] = r
    C.column_dimensions["A"].width = max(C.column_dimensions["A"].width or 0, 60)
    return out


# ---------- Coord：C0 由下往上對帳 ----------
def coord_c0(wb, SIL, R):
    C = wb["Coord"]; P = wb["PL"]
    C.column_dimensions["F"].width = 46; C.column_dimensions["G"].width = 70
    rb = lab(P, K["PLB"]); g = lambda p: lab(P, p, rb, exact=True)
    lay = dict(wmk=g("白牌 AI 乙太網路交換器市場"), sh0=lab(P, "智邦白牌有效份額（FY2026 校準）", rb), trn=g("AWS Trainium 顆數 × 情境顆數係數"), vpc0=lab(P, "每顆 Trainium 的智邦營收", rb),
               nai=g("非 AI 營收"), aish=g("AI（交換器＋網路應用產品）÷ 營收"))
    N = SIL.NAMES
    r = C.max_row + 3
    C.cell(r, 1, "C0 由下往上對帳（三層基準協調規則 v1.4.2 C0 第 2 點；v0.4.5 新增）：比較基準是公司實績（第 4 節 C0〔實績〕：月營收 vs 層級隱含值）；本模型自層級讀入的同源值只列在第 2 節「讀取層級」，不判定、不計對帳中。差距超過 ±15% 標「對帳中」，不改上游值，由主控開對帳單。").font = BOLD
    c0 = r; r += 1
    C.cell(r, 1, "1. 讀哪一層、哪一版").font = BOLD; r += 1
    for j, h in enumerate(["項目", "值", "版本／檔案", "本模型用途", "備註"], 1):
        c = C.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    ver = f"Siliconomics {SIL.VERSION}（{SIL.FILE}）"
    flg = "／".join(str(SIL.RECO_FLAG[y]) for y in (2026, 2027, 2028, 2029)); alt = "／".join(f"{SIL.ALT_RATIO[y]:.2f}" for y in (2026, 2027, 2028, 2029))
    wt = "／".join(f"{N['SIF_WTAnchor_Base'][i]:.2f}" for i in (1, 2, 3))
    NET = "markets/network v0.2.3（dist 20261026_AI網通市場模型_v0.2.3.xlsx）"
    for a, b, c, d, e in (
        ("硬體股讀哪一層", "Siliconomics（零組件層；基準）＋ markets/network（網通市場層）", ver + "；" + NET, "情境顆數係數、匯率、Wattonomics 錨定、對帳中旗標讀 Siliconomics；交換器市場、Trainium 顆數、AI IT 資本支出讀網通市場層", "下游只註明版本、不自行重估（專案規則第 3 條）"),
        ("AI 後端 scale-out 交換器市場（情境 A 原始顆數）", "US$B；In 頁 mkt_26–mkt_29", NET + "（Mkt!C7:F7）", "PL 交換器市場 × 情境顆數係數", "Siliconomics 無同口徑名稱（交換器市場只在網通市場層）"),
        ("非 NVIDIA scale-up 乙太網路交換匣市場", "US$B；In 頁 su_26–su_29（公式）", NET + "（Units 頁顆數 × In 頁每顆內容）", "PL 白牌市場的一部分", "每顆內容與 Siliconomics c_TRN／c_ASIC／c_AMD 同值"),
        ("AWS Trainium 顆數", "／".join(f"{N['SIF_UnitsPlat_trn'][i]:.2f}" for i in (1, 2, 3, 4)) + " 百萬顆", NET + "（Units!B10:E10）＝" + ver + " SIF_UnitsPlat_trn", "In 頁 trn_26–trn_29；網路應用產品營收", "同源（見第 2 節）"),
        ("AI IT 資本支出（情境 B＝原始 × 顆數係數）", "／".join(f"{v:,.0f}" for v in N["SIF_AIITCapex_Base"]) + " US$B", NET + "（Mkt!C27:F27）；" + ver + " SIF_AIITCapex_Base", "In 頁 itc_26–itc_29（只用於 Units、Recon 對照）", "同源（見第 2 節）"),
        ("情境顆數係數（2028、2029）", f"A 1.0／1.0；B {SIL.COEF_B_TXT}；C {_umv(wb, 'um28_C'):g}／{_umv(wb, 'um29_C'):.3g}", f"tsmc v0.5.4（In!E37:E42；Siliconomics {SIL.VERSION} 基準係數）", "In 頁 um28_A–um29_C", "情境 B＝Siliconomics 基準"),
        ("匯率（Siliconomics 基準值）", f"{SIL.base('fx_twd'):.1f} NT$/US$", ver, "In 頁 fx", "唯讀"),
        ("Wattonomics 錨定 SIF_WTAnchor_Base（wta_27–29）", wt, ver, "只用於 Sens「Wattonomics 錨定」案例，不進目標價", "Wattonomics 現行版本 v0.4.0（本模型不直接讀）"),
        ("對帳中旗標 SIF_RecoFlag_<yyyy>、SIF_DeployGW_AltRatio_<yyyy>", f"旗標 {flg}；比值 {alt}", ver, "C4 兩讀數（本頁上方）", "另一側讀數＝Wattonomics 換算的產業 GW；本模型交換器市場與 Trainium 顆數同乘比值")):
        for j, v in enumerate((a, b, c, d, e), 1):
            C.cell(r, j, v)
        r += 1
    r += 1
    C.cell(r, 1, "2. 讀取層級（同源，不判定；CY＝FY）：本模型自層級讀入的值，差距恆為 0，無檢驗力，故不進 C0 判定（規則 v1.4.2）").font = BOLD; r += 1
    for j, h in enumerate(["項目", "CY2026", "CY2027", "CY2028", "CY2029", "單位與口徑", "來源與證據等級"], 1):
        c = C.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    flags = []
    YC = "BCDE"

    def block(title, model_fs, layer_vals, unit, src, fmt="#,##0.0", model_label="本模型", layer_label="Siliconomics 層", tol=0.15, ref=False):
        nonlocal r
        C.cell(r, 1, title).font = BOLD; r += 1
        C.cell(r, 1, f"　{model_label}"); C.cell(r, 6, unit); C.cell(r, 7, src)
        for k, c in enumerate(YC):
            C[f"{c}{r}"] = model_fs[k]; C[f"{c}{r}"].number_format = fmt
        m = r; r += 1
        C.cell(r, 1, f"　{layer_label}")
        for k, c in enumerate(YC):
            C[f"{c}{r}"] = layer_vals[k]; C[f"{c}{r}"].number_format = fmt; C[f"{c}{r}"].font = BLUE
        l = r; r += 1
        C.cell(r, 1, f"　差距（{model_label} ÷ {layer_label} − 1）" if ref else "　差距（本模型 ÷ 層 − 1）")
        for c in YC:
            C[f"{c}{r}"] = f"={c}{m}/{c}{l}-1"; C[f"{c}{r}"].number_format = "+0.0%;-0.0%"
        d = r; r += 1
        if ref:
            C.cell(r, 1, f"　判定（參考：|差距| > {tol:.0%}＝層級差距；不標本公司對帳中）")
            for c in YC:
                C[f"{c}{r}"] = f'=IF(ABS({c}{d})>{tol},"層級差距","一致")'
            r += 1
        else:
            C.cell(r, 1, "　判定（讀取層級，同源，不判定；不計入對帳中項目數）")
            for c in YC:
                C[f"{c}{r}"] = "同源（不判定）"
            flags.append(r); r += 1
        return m, l, d
    block("(1) AI IT 資本支出（情境 B＝In 頁原始值 × 顆數係數；US$B）", ["=itc_26", "=itc_27", "=itc_28*um28_B", "=itc_29*um29_B"], list(N["SIF_AIITCapex_Base"]),
          "US$B；加速器顆數 × 每顆 IT capex（含 ASIC）× 顆數係數", "Siliconomics 基準層（AI IT 資本支出）；Derived（markets/network v0.2.3 讀入）")
    block("(2) AWS Trainium 顆數（情境 A 原始顆數；百萬顆）", ["=trn_26", "=trn_27", "=trn_28", "=trn_29"], [N["SIF_UnitsPlat_trn"][i] for i in (1, 2, 3, 4)],
          "百萬顆；網通市場層 Units 頁", "Siliconomics 平台顆數（SIF_UnitsPlat_trn）；Assumed（年出貨未揭露）", "0.00")
    r += 1
    C.cell(r, 1, "層級之間（參考；Siliconomics 對帳單 r3 處理，不計入本公司 C0）").font = BOLD; r += 1
    C.cell(r, 1, "　下列差距是 Wattonomics 與 Siliconomics 兩層之間的差距，不是智邦自己的量對其所讀層級值的差距；本公司依 C4 並列兩讀數，不裁決、不改上游。"); r += 1
    m5, l5, d5 = block("(3) 產業部署 GW：Siliconomics 基準對 Wattonomics 換算值（兩層之間的差距）", list(N["SIF_DeployGW_Base"]), [N[f"SIF_DeployGW_Alt_{y}"] for y in (2026, 2027, 2028, 2029)],
                       "GW；Siliconomics 基準部署 GW 對 Wattonomics 資本支出與電力路徑換算的需求側讀數", "Wattonomics v0.3.8 經 Siliconomics 換算；Derived（需求側）", "0.00",
                       model_label="Siliconomics 基準", layer_label="Wattonomics 換算值（需求側）", ref=True)
    r += 1
    C.cell(r, 1, "3. 結論（C0；判定見第 4 節 C0〔實績〕表）").font = BOLD; r += 1
    C.cell(r, 1, "對帳中項目數（C0〔實績〕判定為「對帳中」者；讀取層級的同源列不判定、不計入）")
    n_other = r; r += 1
    C.cell(r, 1, "C0 結論（白話）")
    c0_concl = r; r += 2
    A4 = c0_actuals(wb, C, r, lay, SIL)
    C[f"B{n_other}"] = f'=IF(B{A4["judge"]}="對帳中",1,0)'
    C[f"B{c0_concl}"] = F(T("C0（實績）：無可比實績（層級值同源）——層級沒有智邦份額或 AI 營收的獨立來源，不判定、不計對帳中（對帳中項目數 0）。"
                          "白牌有效份額與每顆 Trainium 營收是本模型以自己的 FY2026 錨點反推，層級隱含值恆等於錨點營收，交換器市場、Trainium 顆數與匯率在比式中消去，不得讀成層級獲得獨立驗證。"
                          "第 4 節表實際檢驗的是錨點：1–10 月累計已達錨點全年的 "), f'TEXT(B{A4["ref_a"]},"0.0%")',
                          T("；錨點隱含 11–12 月月均營收比 10 月實績 "), f'TEXT(B{A4["ref_b"]},"+0.0%;-0.0%")',
                          T("。（描述：1–10 月累計對層級同期隱含值 "), f'TEXT(B{A4["d"]},"+0.0%;-0.0%")', T("、最近一季年化對全年 "), f'TEXT(C{A4["d"]},"+0.0%;-0.0%")', T("，第二讀數落在年度後半而偏高。）"
                          "本模型自層級讀入的同源值（第 2 節）不判定。Siliconomics 基準部署 GW 與 Wattonomics 換算的需求側讀數在 CY2027–CY2029 差距 "),
                          f'TEXT(C{d5},"+0%")', T("、"), f'TEXT(D{d5},"+0%")', T("、"), f'TEXT(E{d5},"+0%")',
                          T("：這是兩層之間的差距（見「層級之間」小節），已由 Siliconomics 對帳單 r3 處理，不計入本公司 C0；本模型依 C4 並列兩讀數目標價（上方），不改上游值，不裁決哪一側正確。"))
    return dict(c0=c0, concl=c0_concl, flags=flags, d5=d5, **A4)


# ---------- 版本字串 ----------
def version(wb, here, coord_rows):
    RD = wb["README"]
    a1 = RD["A1"].value
    assert f"v{VER}" in a1.split("；", 1)[0], a1[:80]
    a1 += (f"；v{VER}（{BUILT}）同版另：版面規格 v1.3 全面改版（新增 Hist、RevDCF 頁，PL、Val、Sens、README 頁末新增區塊）與三層協調 C0（實績）補公司實績對帳"
           "（Coord 頁末「C0〔實績〕」：1–10 月月營收 vs 層級隱含值，白牌份額與每顆 Trainium 營收由本模型校準→無可比實績，不判定；同源列標「讀取層級（同源，不判定）」）；既有數值、加權目標價與評等不變")
    RD["A1"].value = a1
    return a1


def apply(wb, SIL, here, coord_rows):
    HR = hist_is(wb)
    PLA = pl_standard(wb, SIL)
    RVA = revdcf(wb)
    VG = val_g(wb)
    ST = sens_post(wb, here); cases_post(wb, here)
    C0 = coord_c0(wb, SIL, coord_rows) if coord_rows else None
    RMA = readme13(wb, SIL, PLA, RVA, coord_rows)
    if coord_rows:
        version(wb, here, coord_rows)
    SO = wb["Sources"]; rs = SO.max_row + 1
    SO.cell(rs, 1, "[Verified] 智邦 2026 年 1–10 月月營收（C0〔實績〕；1–9 月 Yahoo 股市營收頁（公司月營收公告彙整），10 月 TechNews 報導；MOPS 原文未直接讀取，網址見 Coord 頁第 4.1 節各列）")
    SO.cell(rs, 2, TN10)
    SO.cell(rs + 1, 1, "[Verified／第三方彙整] 智邦損益表歷史 FY2022–FY2025（Hist 頁；S&P Global Market Intelligence 經 stockanalysis.com，2026-08-10 更新）")
    SO.cell(rs + 1, 2, "https://stockanalysis.com/quote/tpe/2345/financials/income-statement/")
    SO.cell(rs + 2, 1, "[Verified] v0.4.6 主要出處：公開資訊觀測站 t164sb03 合併資產負債表 115/09/30、t164sb04 合併綜合損益表 115 年第 3 季（千元；companyId 2345；2026-11-15 讀取）——3Q26 單季損益、1–3Q 累計、資產負債表科目；逐筆見 accton/data/accton_facts_20261115.json")
    SO.cell(rs + 2, 2, "https://mops.twse.com.tw/mops/#/web/t164sb03")
    SO.cell(rs + 3, 1, "[Verified／資料商轉載財報科目] 一年內到期長期借款 2026-09-30 480,000 千元（MOPS 摘要未單列；財報狗季表）")
    SO.cell(rs + 3, 2, "https://statementdog.com/analysis/2345/liabilities-and-equity")
    SO.cell(rs + 4, 1, "待補（人工）：3Q26 法說產品別比例與 4Q26 公司指引原文——截至 2026-12-24 未取得")
    wb._v045 = dict(HR=HR, PL=PLA, RV=RVA, VG=VG, ST=ST, C0=C0, RM=RMA)
    return f"v045_post：Hist {len(HR)} 列；PL 標準損益表 {PLA['start']} 起；RevDCF；Val 0.7；Sens 主圖表 {ST}；README v1.3 {len(RMA)} 列；C0 {'有' if C0 else '無（無 Coord 頁）'}"
