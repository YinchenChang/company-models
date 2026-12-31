# build_kaori.py 的後半（由 build_kaori.py 以 exec 載入，共用同一命名空間）：DCF、Val、Sens、Coord、RevDCF、Recon、Sources；README 在 build_part3.py
FY_X = list(range(2027, 2033))
DCFW = wb.create_sheet("DCF")
DCFW["A1"] = ("DCF — 標準版：無槓桿自由現金流 FCFF＝NOPAT＋折舊攤銷 − 資本支出 − 營運資金增加；WACC 折現到評價日 2026-12-31（期中慣例；FY2027 起整年）；"
              "終值＝NOPAT ×（1＋g）×（1 − g ÷ RONIC）÷（WACC − g）。共用模組 tools/fcff_dcf.py；規格 docs/plan/個股DCF標準規格.md。金額：十億新台幣。")
DCFW["A2"] = ("EBIT 取 PL 頁各情境「營業利益」（IFRS 合併，無 Non-GAAP 調整）；NOPAT＝EBIT ×（1 − tax_f）。折舊攤銷、資本支出、營運資金比例見 In 頁；FY2029 起資本支出比例線性收斂到穩態；穩態（FY2032）資本支出由終值假設推導：資本支出＝折舊＋營運資金增加＋ g ÷ RONIC × NOPAT，使最後一年 FCFF ÷ NOPAT＝1 − g ÷ RONIC（規格 v1.1 第 1 節；見下方「終值再投資」）。"
              "淨現金由資產負債表日 2026-09-30 滾到評價日 2026-12-31（stub：4Q26 FCFF 用 Q 頁模型季度數）。國內第五、六次可轉債 40 億元於 2026-10 完成、尚未入 9-30 資產負債表，"
              "以期後事項計入（現金加、債務加；價外，規格 3a 列債務）。資本支出高（橋科廠、中壢、泰國、新液冷廠）使 FY2027–FY2028 FCFF 偏低，是 DCF 低於同業倍數法的主因之一。")
STUB_Q4 = "(Q!$F$8*(1-tax_f)+Q!$F$4*(fc_da-fc_cx-fc_cx_d)-fc_wc*(Q!$G$4-Q!$B$4)*stub_frac)"
DP = [dict(name=s, label={"A": "情境 A（樂觀）", "B": "情境 B（基準）", "C": "情境 C（保守）"}[s] + "：" + SCN_T[s].split("：")[1],
           rev={y: f"PL!{FC[y]}{PB[s]['rev']}" for y in FY_X}, rev0=f"PL!{FC[2026]}{PB[s]['rev']}",
           ebit={y: f"PL!{FC[y]}{PB[s]['oi']}" for y in FY_X}, tax={y: "tax_f" for y in FY_X}, ebit_note="PL 頁營業利益（IFRS 合併）", stub_fcff=STUB_Q4) for s in SC]
RD_ = FD.write_detail(DCFW, 4, DP, FY_X, 1.0, conv_from=2029, title="三情境 FCFF 明細（NT$B；會計年度＝日曆年，FY2027 起整年）", fmt="#,##0.000", stub=True)
RD_["end"] = FD.write_checks(DCFW, RD_["end"], nc_bs="3.140+0.99*4.0+(0.07122+0.028488)+0.534+0.206-(3.510+0.072+0.976+4.0)-(0.108+0.422)-0.013",
                             nc_note="2026-09-30 資產負債表（NT$B）：現金 3.140＋CB 期後現金 3.96（40 億 × 0.99）＋定期存款 0.0997（攤銷後成本金融資產流動 0.071＋非流動 0.028；115Q3 附註九，未質押）＋非營業投資 0.740（FVOCI 0.534＋權益法 0.206）− 債務本金（短期借款 3.510＋一年內到期 0.072＋銀行長期 0.976＋CB 4.0）− 租賃 0.530（流動 0.108＋非流動 0.422）− 非控制權益 0.013（MoneyDJ 合併資產負債表）")
# ---- 終值再投資（規格 v1.1 第 1 節）：每情境的長期穩態資本支出比例由終值假設推導，覆寫 write_detail 的 cxr 列 ----
_r = RD_["end"] + 1
DCFW.cell(_r, 1, "終值再投資（每情境；規格 v1.1 第 1 節）：最後一年資本支出 ÷ 營收 ＝ 折舊 ÷ 營收 ＋（g ÷ RONIC × NOPAT − 營運資金增加）÷ 營收").font = BOLD
for j_, h_ in enumerate(["項目", "說明", "情境 A", "情境 B", "情境 C"], 1):
    c_ = DCFW.cell(_r + 1, j_, h_); c_.font = BOLD; c_.fill = HDR
_LC = RD_["col"][FY_X[-1]]
_CXR = _r + 2
DCFW.cell(_CXR, 1, "長期穩態資本支出 ÷ 營收 cx_ss（取代 In 頁輸入）"); DCFW.cell(_CXR, 2, "＝最後一年折舊比例 ＋（g_tv ÷ RONIC × NOPAT − fc_wc × 營收增量）÷ 營收")
for j_, s_ in enumerate(SC):
    D_ = RD_["paths"][s_]; cl_ = "CDE"[j_]
    DCFW[f"{cl_}{_CXR}"] = f"={_LC}{D_['dar']}+(g_tv/ronic*{_LC}{D_['nopat']}-fc_wc*{_LC}{D_['drev']})/{_LC}{D_['rev']}"
    DCFW[f"{cl_}{_CXR}"].number_format = "0.00%"
    wb.defined_names[f"cx_ss_{s_}"] = DefinedName(f"cx_ss_{s_}", attr_text=f"DCF!${cl_}${_CXR}")
    for y_ in FY_X:
        k_ = max(0, FY_X.index(y_) - FY_X.index(2029) + 1); n_ = len(FY_X) - FY_X.index(2029)
        DCFW[f"{RD_['col'][y_]}{D_['cxr']}"] = (f"=fc_cx+(cx_ss_{s_}-fc_cx)*{k_}/{n_}+fc_cx_d" if k_ else "=fc_cx+fc_cx_d")
DCFW.cell(_CXR + 1, 1, "檢查：延伸期終點年 FCFF ÷ NOPAT − (1 − g ÷ RONIC)（應為 0）"); DCFW.cell(_CXR + 1, 2, "規格 v1.1 第 1 節：終點年淨再投資＝g ÷ RONIC × NOPAT")
DCFW.cell(_CXR + 2, 1, "檢查：終值假設自洽（價值驅動式終值 − 最後一年 FCFF ×（1＋g）÷（WACC − g）；應為 0）"); DCFW.cell(_CXR + 2, 2, "兩式一致時，Sens「終值改用 FCFF ×（1＋g）」無鑑別力")
for j_, s_ in enumerate(SC):
    D_ = RD_["paths"][s_]; cl_ = "CDE"[j_]
    DCFW[f"{cl_}{_CXR + 1}"] = f"={_LC}{D_['fcff']}/{_LC}{D_['nopat']}-(1-g_tv/ronic)"; DCFW[f"{cl_}{_CXR + 1}"].number_format = "0.000000"
    DCFW[f"{cl_}{_CXR + 2}"] = f"={_LC}{D_['fcff']}*(1+g_tv)/(wacc-g_tv)-{_LC}{D_['nopat']}*(1+g_tv)*(1-g_tv/ronic)/(wacc-g_tv)"; DCFW[f"{cl_}{_CXR + 2}"].number_format = "0.000000"
CXSS_ROW = _CXR
RD_["end"] = _CXR + 4
DCFW.column_dimensions["A"].width = 60; DCFW.column_dimensions["B"].width = 40
for _c in "CDEFGH": DCFW.column_dimensions[_c].width = 13

# ---------------- Val ----------------
V = wb.create_sheet("Val")
T = {}
V["A1"] = "Val — 估值（新台幣）：目標價＝DCF 與 Comparable（相對倍數調整後）加權；市場隱含倍數、反向檢驗見 RevDCF 頁"
V["A2"] = ("Comparable 同業：雙鴻、奇鋐、健策、富世達、台達電（台灣散熱與電源）、Vertiv、Bloom Energy、Alfa Laval（海外熱交換與燃料電池）共 8 家（工作單 20261207 第 3 節）。前瞻 P/E＝2026-11-20 收盤 ÷ 資料商前瞻 EPS"
           "（前瞻 EPS＝資料商頁面當日價格 ÷ 該頁 Forward PE；頁面日期見各列，日期不一致者已註明）。目標價看本模型基本 EPS，同業為資料商（混合口徑）前瞻 EPS，口徑差異見 Recon。")
V.cell(4, 1, "1. 現價與市場隱含倍數").font = BOLD
hdr(V, 5, ["項目", "A", "B", "C", "說明"])
V.cell(6, 1, "現價（2026-11-20 收盤）"); V["B6"] = "=px"; V["B6"].number_format = "#,##0.00"
for rr, lab, y in ((7, "現價 ÷ FY2026 EPS（錨點）", 2026), (8, "現價 ÷ FY2027 EPS（模型）", 2027), (9, "現價 ÷ FY2028 EPS（模型）", 2028), (10, "現價 ÷ FY2029 EPS（模型）", 2029)):
    V.cell(rr, 1, lab)
    for j, s in enumerate(SC):
        c = "BCD"[j]; V[f"{c}{rr}"] = f"=px/PL!{FC[y]}{SUMR[(s, 'eps')]}"; V[f"{c}{rr}"].number_format = "0.0"
V["E8"] = "FY2027 三情境的差異只來自毛利率加減（市場倍數情境從 FY2028 起）"
t0 = 13; T["t0"] = t0
V.cell(t0, 1, "0. 目標價（DCF 與 Comparable 加權；三情境欄 B／C／D＝A 樂觀／B 基準／C 保守）").font = BOLD
SDCF = FD.write_summary(wb, V, t0 + 1, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], fmt="#,##0.00",
                        title="0.1 DCF（標準版：無槓桿自由現金流 FCFF＋WACC；明細見 DCF 頁；B／C／D＝A 樂觀／B 基準／C 保守）", beta_note="自算產業 β（TW 散熱／電源同業中位數）以本公司市值 D/E 重新加槓桿")
for _k in ("pvx", "pvtv", "ev", "nc", "stub", "ncr"):
    for _c in "BCD": V[f"{_c}{SDCF[_k]}"].number_format = "#,##0.000"
T.update({k: v for k, v in SDCF.items()})
r_ = t0 + 23
def tset(r, key, label, fs, fmt, note=""):
    V.cell(r, 1, label); T[key] = r
    for c, f in zip("BCD", fs):
        if f is None: continue
        V[f"{c}{r}"] = f; V[f"{c}{r}"].number_format = fmt
    if note: V[f"E{r}"] = note
V.cell(r_, 1, "0.2 Comparable（台灣散熱與電源、海外熱交換與燃料電池同業前瞻 P/E）").font = BOLD; r_ += 1
hdr(V, r_, ["同業與前瞻 P/E", "代號", "前瞻 12 月 P/E", "日期", "來源", "標記"]); T["ph"] = r_; r_ += 1
P1 = r_
PEERS = (("雙鴻", "3324.TWO", "=794/(1710/24.96)", "stockanalysis 2026-09-24：價格 1,710 ÷ Forward PE 24.96；2026-11-20 收盤 794（雙鴻模型同表）"),
         ("奇鋐", "3017.TW", "=2205/(3585/27.04)", "stockanalysis 2026-10-05：價格 3,585 ÷ Forward PE 27.04；2026-11-20 收盤 2,205"),
         ("健策", "3653.TW", "=3705/(6920/69.92)", "stockanalysis 2026-09-24：價格 6,920 ÷ Forward PE 69.92；2026-11-20 收盤 3,705"),
         ("富世達", "6805.TW", "=1430/(1930/17.86)", "stockanalysis 頁面日期 2026-12-01（晚於收盤日）：價格 1,930 ÷ Forward PE 17.86；2026-11-20 收盤 1,430（日期不一致，前瞻 EPS 可能已含 3Q 更新）"),
         ("台達電", "2308.TW", "=900/(1560/30.51)", "stockanalysis 2026-10-22：價格 1,560 ÷ Forward PE 30.51（同台達電模型）；2026-11-20 收盤 900"),
         ("Vertiv", "VRT", "=166.240005/(207.93/26.21)", "stockanalysis 2026-10-27：價格 207.93 ÷ Forward PE 26.21（美元；同 Vertiv 模型 Val 頁）；2026-11-20 收盤 166.24"),
         ("Bloom Energy", "BE", "=142.39/(163.02/33.43)", "stockanalysis 頁面日期 2026-11-27（晚於收盤日）：價格 163.02 ÷ Forward PE 33.43（美元）；2026-11-20 收盤 142.39（日期不一致）"),
         ("Alfa Laval", "ALFA.ST", "=510/(544.4/24.13)", "stockanalysis 頁面日期 2026-10-26：價格 544.40 瑞典克朗 ÷ Forward PE 24.13；2026-11-20 收盤 510 克朗"))
for nm, tk, pe, src in PEERS:
    V.cell(r_, 1, nm); V.cell(r_, 2, tk); cc = V.cell(r_, 3, pe); cc.font = BLUE; cc.number_format = "0.0"
    V.cell(r_, 4, "2026-11-20"); V.cell(r_, 5, "P/E＝2026-11-20 收盤（價格檔）÷ 資料商前瞻 EPS；" + src); V.cell(r_, 6, "Interested-party（賣方共識）"); r_ += 1
P2 = r_ - 1; T["p1"], T["p2"] = P1, P2
tset(r_, "pmed", "同業前瞻 P/E 中位數", [f"=MEDIAN(C{P1}:C{P2})", None, None], "0.0", "8 家同業；高力自身不入中位數；中國 A 股不列（結構性溢價）"); r_ += 1
tset(r_, "feps", "12 個月後的前瞻 EPS（情境加權）", ["=" + "+".join(f"tp_w{s}*(ntm_w27*PL!{FC[2027]}{PB[s]['eps']}+ntm_w28*PL!{FC[2028]}{PB[s]['eps']}+ntm_w29*PL!{FC[2029]}{PB[s]['eps']})" for s in SC), None, None], "0.00",
     '="目標時點 "&TEXT(tgt_date,"yyyy-mm-dd")&"（股價日＋12 個月，自動算）起算的未來 12 個月：FY2027 "&TEXT(ntm_w27,"0.0%")&"、FY2028 "&TEXT(ntm_w28,"0.0%")&"、FY2029 "&TEXT(ntm_w29,"0.0%")'); r_ += 1
tset(r_, "comptp", "Comparable 目標價", [f"=B{T['pmed']}*B{T['feps']}", None, None], "#,##0.00", "同業中位數 × 上列 EPS"); r_ += 2
V.cell(r_, 1, "0.3 結論").font = BOLD; r_ += 1
hdr(V, r_, ["項目", "數值", "上檔空間", "", "說明"]); T["h3"] = r_; r_ += 1
T["c0"] = r_
tset(r_, "dcftp", "DCF 目標價", [f"=B{SDCF['dcf']}", f"=B{r_}/px-1", None], "#,##0.00", "引用 0.1：三情境價值推到 12 個月後的加權"); V[f"C{r_}"].number_format = "+0.0%;-0.0%;0.0%"; r_ += 1
tset(r_, "compadj", "Comparable（調整後，進加權）", ["=tp_comp_adj", f"=B{r_}/px-1", None], "#,##0.00", "同業中位數 × EPS × 相對倍數調整係數（0.5 節；高力無 Bloomberg 前瞻倍數歷史，係數＝1，不調整）"); V[f"C{r_}"].number_format = "+0.0%;-0.0%;0.0%"; r_ += 1
tset(r_, "comp2", "Comparable 目標價（市場主流同業法）", [f"=B{T['comptp']}", f"=B{r_}/px-1", None], "#,##0.00", "市場主流同業法"); V[f"C{r_}"].number_format = "+0.0%;-0.0%;0.0%"; r_ += 1
tset(r_, "tpw", "目標價（DCF 與 Comparable 加權）", [f"=tp_w_dcf*B{T['dcftp']}+(1-tp_w_dcf)*tp_comp_adj", f"=B{r_}/px-1", None], "#,##0.00", "DCF 權重 × DCF 目標價＋（1 − DCF 權重）× Comparable（調整後）；權重見 In 頁")
V[f"C{r_}"].number_format = "+0.0%;-0.0%;0.0%"; r_ += 1
tset(r_, "cons", "市場共識目標價（3Q26 財報前）", ["=cons_tp", f"=B{r_}/px-1", None], "#,##0.00", "stockanalysis 2026-10-02（7 位分析師）；只作對帳，不作校準"); V[f"C{r_}"].number_format = "+0.0%;-0.0%;0.0%"; r_ += 1
tset(r_, "pxr", "現價（2026-11-20 收盤）", ["=px", None, None], "#,##0.00", "Yahoo Finance 日線收盤（價格檔）"); r_ += 1
T["c1"] = r_ - 1
tset(r_, "upw", "上檔空間：加權目標價", [f"=B{T['tpw']}/px-1", None, None], "0.0%", "相對現價"); r_ += 1
tset(r_, "upc", "上檔空間：Comparable 目標價（未調整）", [f"=B{T['comp2']}/px-1", None, None], "0.0%"); r_ += 1
tset(r_, "geps", "與市場共識的差距：EPS 因素（本模型 FY2026 錨點 EPS ÷ 共識 EPS − 1；共識為 3Q26 財報前）", [f"=a26_eps/cons_eps26-1", None, None], "0.0%", "共識為 3Q 財報前，只作對照；FY2027、FY2028 共識：未找到"); r_ += 1
tset(r_, "band", "價格帶（DCF 保守～樂觀；推到 12 個月後）", [f'=TEXT(D{SDCF["v12"]},"#,##0")&"～"&TEXT(B{SDCF["v12"]},"#,##0")', None, None], "@", "C 情境價值～A 情境價值"); r_ += 1
V.cell(r_, 1, "目標價方法"); V[f"B{r_}"] = "加權目標價＝DCF（標準版 FCFF＋WACC，三情境加權）與 Comparable（同業前瞻 P/E 中位數 × 本公司 FY2027–FY2028 EPS × 10 年相對倍數調整係數）各半；投資建議依上檔空間固定規則。"; T["m"] = r_; r_ += 1
for k_ in ("dcftp", "compadj", "tpw"): V[f"B{T[k_]}"].fill = KEY
V.cell(T["tpw"], 1).font = BOLD
defname("tp_final", f"Val!$B${T['tpw']}"); defname("tp_dcf", f"Val!$B${T['dcftp']}"); defname("tp_comp", f"Val!$B${T['comptp']}")
V["A3"] = f"目標價：見第 0 節（本頁第 {t0} 列起；DCF 與 Comparable 加權）"
V.column_dimensions["A"].width = 62
for c in "BCD": V.column_dimensions[c].width = 16
V.column_dimensions["E"].width = 80
# 相對倍數調整（0.5 節）
RMR = RMX.add_block(wb, V, own="8996.TW", peers=[(n, t) for n, t, _, _ in PEERS], metric="PE",
                    comp_ref=f"Val!$B${T['comptp']}", pxfmt="#,##0.00", own_name="高力")
T["rm"] = RMR
# 上檔空間級距與投資建議
GR = V.max_row + 3
_U = f"B{T['upw']}"
V.cell(GR - 1, 1, "0.4 上檔空間級距與投資建議（依「上檔空間：加權目標價」；固定規則）").font = BOLD
tset(GR, "grade", "上檔空間級距", [f'=IF({_U}>0.5,"大於 50%",IF({_U}>0.25,"25%–50%",IF({_U}>=0,"0%–25%",IF({_U}>=-0.25,"0%～−25%",IF({_U}>=-0.5,"−25%～−50%","小於 −50%")))))', None, None], "General", "分六級；負值區間同樣重要")
tset(GR + 1, "rec", "投資建議", [f'=IF({_U}>0.5,"強力買進",IF({_U}>0.25,"買進",IF({_U}>=-0.25,"中立",IF({_U}>=-0.5,"放空","強力放空"))))', None, None], "General",
     "大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空（剛好 +25% 為中立）")
V.cell(GR + 2, 1, "估值評等（與投資建議相同；自由現金流為正，收支關卡不適用）"); V[f"B{GR + 2}"] = f"=B{GR + 1}"; T["rate"] = GR + 2
REC = f"Val!B{T['rec']}"

# ---------------- Sens ----------------
SE = wb.create_sheet("Sens")
SE["A1"] = ("Sens — 敏感度。第一部分：目標價參數（標準版 DCF 的折現與資本參數，閉式公式）；第二部分：業務主因（每個案例改一個輸入後整本重建、LibreOffice 重算，快照 kaori/sens.json；"
            "In 頁改動後須重跑 kaori/sens_kaori.py，否則模型狀態顯示 STALE）。加權目標價一次動一個輸入，Comparable 不變（DCF 權重案例除外）。")
SE["A2"] = "讀法：相對基準＝案例加權目標價 ÷ 基準加權目標價 − 1。"
TPS0 = 3
_tvs = FD.write_sens(SE, TPS0, RD_, list(SC), ["tp_wA", "tp_wB", "tp_wC"], comp_ref="tp_comp_adj", base_ref=f"Val!$B${T['tpw']}", fmt="#,##0.00",
                     title="目標價參數敏感度（標準版 DCF）：加權目標價一次動一個參數；Comparable 不變（DCF 權重案例除外）", w_dcf_lohi=True)
for _r in range(_tvs[0], _tvs[1] + 1):
    _l = str(SE.cell(_r, 1).value or "")
    if _l.startswith("終值改用 FCFF"):
        SE.cell(_r, 2).value = str(SE.cell(_r, 2).value) + "。注意：長期穩態資本支出已由終值假設推導（最後一年 FCFF ÷ NOPAT＝1 − g ÷ RONIC，DCF 頁檢查列），此條件成立時兩種終值算法結果相同，本案例無鑑別力（與基準相同）"
    if _l.startswith("永續成長率 g"):
        _v = SE.cell(_r, 2).value
        SE.cell(_r, 2).value = _v + '&"；g 受 rf 上限（g＝MIN(上限, rf)，rf "&TEXT(rf,"0.00%")&"）：高值被封頂＝基準"'
    if _l.startswith("WACC ±1pt"):
        SE.cell(_r, 2).value = str(SE.cell(_r, 2).value) + "（閉式：最後一年資本支出比例固定為基準推導值；終值隨 g、RONIC 重算）"
r_ = _tvs[1] + 1
# 自訂案例：擴產期資本支出 +5pt（閉式）
SE.cell(r_ + 1, 1, "資本支出 ÷ 營收 +5pt（擴產期；只有高）"); SE.cell(r_ + 1, 2, "每年資本支出比例 +5pt（橋科廠、中壢、泰國、新液冷廠總額未揭露，基準 13% 為 Assumed）"); SE.cell(r_ + 1, 8, "fc_cx")
SE.cell(r_ + 1, 3, "—"); SE.cell(r_ + 1, 4, "—")
_dcfx = "+".join(f"{w}*{FD.value_expr(RD_, n, cxd='(fc_cx_d+0.05)')}" for w, n in zip(["tp_wA", "tp_wB", "tp_wC"], SC))
SE.cell(r_ + 1, 5, f"=tp_w_dcf*({_dcfx})+(1-tp_w_dcf)*tp_comp_adj").number_format = "#,##0.00"
SE.cell(r_ + 1, 6, f"=E{r_ + 1}/G{r_ + 1}-1").number_format = "+0.0%;-0.0%;0.0%"
SE.cell(r_ + 1, 7, f"=Val!$B${T['tpw']}").number_format = "#,##0.00"
SE_FD_LAST = r_ + 1
for _r in range(_tvs[0], _tvs[1] + 1):   # β 案例同時動 beta_u（β 由 beta_u 重新加槓桿；覆蓋核對的鍵欄）
    if SE.cell(_r, 8).value == "beta": SE.cell(_r, 8).value = "beta、beta_u"
# 業務主因表
BIZ = [("q4g", "4Q26 營收季增", "%"), ("q_gm", "4Q26 毛利率", "%"), ("q_opx", "4Q26 營業費用率", "%"),        ("phe_26", "板式熱交換器占 FY2026 營收", "%"), ("lcs_26", "液冷占熱能產品（FY2026）", "x"),
       ("rel_lc_27", "液冷份額 FY2027 相對值", "x"), ("rel_lc_28", "液冷份額 FY2028 相對值", "x"), ("rel_lc_29", "液冷份額 FY2029 相對值", "x"),
       ("rel_fc_27", "燃料電池份額 FY2027 相對值", "x"), ("rel_fc_28", "燃料電池份額 FY2028 相對值", "x"), ("rel_fc_29", "燃料電池份額 FY2029 相對值", "x"),
       ("mk_adj", "設施冷卻市場 2028–2029 倍數（Wattonomics 風險）", "x"), ("mf_adj", "自建發電市場 2028–2029 倍數（Wattonomics 風險）", "x"),
       ("g_phe_27", "板式熱交換器年增 FY2027", "%"), ("g_phe_28", "板式熱交換器年增 FY2028", "%"), ("g_phe_29", "板式熱交換器年增 FY2029", "%"),
       ("gm_x", "毛利率相對 FY2026 變動", "pt"), ("phi", "營業費用彈性", "x"), ("opx_adj", "營業費用額外占營收比", "pt"), ("nop_f", "業外淨額", "NT$B"), ("nir_f", "稅後淨利 ÷ 稅前", "%"),
       ("sh_g", "股數年變動", "%"), ("kd", "稅前債務成本 kd（±1pt）", "%"), ("fc_da_ss", "長期穩態折舊攤銷 ÷ 營收（對目標價零影響：穩態資本支出隨折舊同步推導）", "%"), ("cash_ac", "攤銷後成本金融資產（定期存款 0.0997）計入現金：基準計入、低＝不計", "0/1"), ("opm_f", "營業利益率收斂係數", "x"), ("tp_g", "收斂基準成長率", "%"), ("cb_conv", "CB 視為已轉換（0／1）", "0/1")]
BR0 = r_ + 4
SE.cell(BR0, 1, "業務主因（整本重建；一次動一個輸入至 In 頁低／高值；快照 kaori/sens.json）").font = BOLD
for j, h in enumerate(["參數", "設定（低／高）", "低：加權目標價", "低：相對基準", "高：加權目標價", "高：相對基準", "基準加權目標價", "鍵", "低：DCF 目標價", "高：DCF 目標價"], 1):
    c = SE.cell(BR0 + 1, j, h); c.font = BOLD; c.fill = HDR
SNAP = None
if os.path.exists(os.path.join(HERE, "sens.json")) and not os.environ.get("KAORI_SENS_RUN"):
    SNAP = json.load(open(os.path.join(HERE, "sens.json"), encoding="utf-8"))
rr = BR0 + 2; BIZR = {}
for key, lab, unit in BIZ:
    SE.cell(rr, 1, lab); SE.cell(rr, 2, f'="{key}：低 "&TEXT({key}_lo,"0.000")&"／高 "&TEXT({key}_hi,"0.000")&"（基準 "&TEXT({key},"0.000")&"）"'); SE.cell(rr, 8, key)
    for col, side in ((3, "低"), (5, "高")):
        v = SNAP["biz"].get(key, {}).get(side) if SNAP else None
        if v:
            SE.cell(rr, col, v["tp"]).number_format = "#,##0.00"
            SE.cell(rr, col + 1, f"={'CE'[(col - 3) // 2]}{rr}/G{rr}-1").number_format = "+0.0%;-0.0%;0.0%"
            SE.cell(rr, 9 if side == "低" else 10, v["dcf"]).number_format = "#,##0.00"
        else:
            SE.cell(rr, col, "—"); SE.cell(rr, col + 1, "—")
    SE.cell(rr, 7, f"=Val!$B${T['tpw']}").number_format = "#,##0.00"
    BIZR[key] = rr; rr += 1
BIZ_LAST = rr - 1
# 組合案例（多個輸入同時改；整本重建快照）
CASES = [("fc_stall", "燃料電池份額停滯（Bloom 擴產放緩或高力供應比重下降；FY2027–29 份額相對值 1.00）", "rel_fc_27=1.0;rel_fc_28=1.0;rel_fc_29=1.0", "rel_fc_27／28／29＝1.00（基準 1.10／1.20／1.25）"),
         ("lc_in10", "液冷營收中機櫃內占比 10%（機櫃內部分改讀 Siliconomics AI 液冷市場成長）", "lc_in=0.10", "lc_in＝10%（基準 0）"),
         ("lc_in20", "液冷營收中機櫃內占比 20%", "lc_in=0.20", "lc_in＝20%（基準 0）"),
         ("lc_in30", "液冷營收中機櫃內占比 30%（區間上緣）", "lc_in=0.30", "lc_in＝30%（基準 0）"),
         ("cb_cp_lo", "CB 轉換價 1,500 元且視為已轉換（價內情形）", "cb_conv=1;cb_cp=1500", "cb_conv＝1、cb_cp＝1,500（基準 cb_conv＝0、cb_cp＝1,800）"),
         ("cb_cp_hi", "CB 轉換價 2,100 元且視為已轉換", "cb_conv=1;cb_cp=2100", "cb_conv＝1、cb_cp＝2,100"),
         ("lc_stall", "液冷份額停滯（新廠投產延後或客戶換代；FY2027–29 份額相對值 1.00）", "rel_lc_27=1.0;rel_lc_28=1.0;rel_lc_29=1.0", "rel_lc_27／28／29＝1.00（基準 1.35／1.40／1.40）")]
rr += 1
SE.cell(rr, 1, "組合案例（整本重建；多個輸入同時改；快照 kaori/sens.json「cases」）").font = BOLD; rr += 1
for j, h in enumerate(["案例", "設定", "案例：加權目標價", "案例：相對基準", "", "", "基準加權目標價", "鍵", "案例：DCF 目標價"], 1):
    if h:
        c = SE.cell(rr, j, h); c.font = BOLD; c.fill = HDR
rr += 1
CASE_ROWS = {}
for ck, clab, cov, cset in CASES:
    SE.cell(rr, 1, clab); SE.cell(rr, 2, cset); SE.cell(rr, 8, "｜".join(x.split("=")[0] for x in cov.split(";")) + "（組合）")
    v = SNAP["cases"].get(ck) if SNAP and "cases" in SNAP else None
    if v:
        SE.cell(rr, 3, v["tp"]).number_format = "#,##0.00"; SE.cell(rr, 4, f"=C{rr}/G{rr}-1").number_format = "+0.0%;-0.0%;0.0%"
        SE.cell(rr, 9, v["dcf"]).number_format = "#,##0.00"
    else:
        SE.cell(rr, 3, "—"); SE.cell(rr, 4, "—")
    SE.cell(rr, 7, f"=Val!$B${T['tpw']}").number_format = "#,##0.00"
    CASE_ROWS[ck] = rr; rr += 1
SE.cell(rr, 1, "註：業務主因與組合案例為快照值（整本重算），非即時公式；基準欄為即時值，快照基準見下方；兩者不同＝模型狀態 STALE")
rr += 2
SE.cell(rr, 1, "豁免（不列案例的鍵）").font = BOLD; rr += 1
EXEMPT = ["phe_25：不列：只影響 FY2025 歷史拆分的顯示（Q 頁、PL 頁 FY2025 欄），不進任何預測與目標價",
          "lcs_25：不列：只影響 FY2025 歷史拆分的顯示（Q 頁、PL 頁 FY2025 欄），不進任何預測與目標價",
          "q_nop：不列：4Q26 業外淨額只影響 FY2026 錨點的 EPS 顯示，不進 FY2027 起 EPS、DCF 與目標價（stub 期用營業利益），敏感度為零",
          "q_nir：不列：4Q26 稅後淨利率只影響 FY2026 錨點的 EPS 顯示，不進 FY2027 起 EPS、DCF 與目標價，敏感度為零"]
EXEMPT_ROWS = []
for t in EXEMPT:
    SE.cell(rr, 1, t); EXEMPT_ROWS.append(rr); rr += 1
rr += 1
import hashlib as _h
BUILD_ID = "kaori-v" + VER + "-" + _h.sha1((open(os.path.join(HERE, "build_kaori.py"), "rb").read() + open(os.path.join(HERE, "build_part2.py"), "rb").read())).hexdigest()[:10]
SE.cell(rr, 1, "build_id"); SE.cell(rr, 4, BUILD_ID); BID_ROW = rr; rr += 1
SE.cell(rr, 1, "輸入指紋（本檔即時重算）"); SE.cell(rr, 4, f"=SUM(In!$D$4:$F${INLAST})"); SE.cell(rr, 4).number_format = "0.000000"; FP_ROW = rr; rr += 1
SE.cell(rr, 1, "輸入指紋（快照；整本重算時）"); SE.cell(rr, 4, SNAP["_base"]["fp"] if SNAP else None); SE.cell(rr, 4).number_format = "0.000000"; FPS_ROW = rr; rr += 1
SE.cell(rr, 1, "模型狀態"); SE.cell(rr, 4, f'=IF(ISNUMBER(D{FPS_ROW}),IF(ABS(D{FP_ROW}-D{FPS_ROW})<0.000001,"CURRENT","STALE"),"STALE")'); STATE_ROW = rr; rr += 1
SE.cell(rr, 1, "快照基準加權目標價（整本重算）"); SE.cell(rr, 4, SNAP["_base"]["tp"] if SNAP else None); SE.cell(rr, 4).number_format = "#,##0.00"; SNAPTP_ROW = rr; rr += 1
SE.cell(rr, 1, "檢查：快照基準 − 即時加權目標價（應為 0）"); SE.cell(rr, 4, f"=IF(ISNUMBER(D{SNAPTP_ROW}),D{SNAPTP_ROW}-Val!$B${T['tpw']},0)"); SE.cell(rr, 4).number_format = "0.000000"; rr += 1
SE.column_dimensions["A"].width = 50; SE.column_dimensions["B"].width = 62
for c in "CDEFGIJ": SE.column_dimensions[c].width = 16

# ---------------- Coord：三層協調（液冷與燃料電池讀 Wattonomics 層） ----------------
CO = wb.create_sheet("Coord")
CO["A1"] = "Coord — 三層協調：高力液冷基準讀 Wattonomics v0.5.3 設施冷卻（機櫃外）；機櫃內占比 lc_in（基準 0）的部分讀 Siliconomics AI 液冷市場成長；燃料電池讀 Wattonomics v0.5.3 自建發電。公司實績對層級隱含值並列。"
CO["A2"] = ("分層判斷：高力液冷產品線同時有機櫃內與機櫃外。機櫃內：In-Rack CDU（250kW 機櫃式 CDU 與 CDM，工商時報 2024-06）、D2C In-Rack CDU 與 MGX 機架分歧管（Computex 2025）；機櫃外：In-Row CDU、浸沒式冷卻槽、後門熱交換器（公司原文與媒體）。"
            "兩個來源都沒有營收拆分：未找到。基準 lc_in＝0（全數讀 Wattonomics 機櫃外，與先前基準相同），機櫃內占比為 Assumed（0–30%），機櫃內部分讀 Siliconomics AI 液冷市場成長指數（比照雙鴻、奇鋐）；Sens 案例 10%／20%／30%。"
            "Siliconomics 市占表的殘差已含高力（雙重計算風險），故高力份額不寫回上游。對帳狀態：Wattonomics 快照未發現設施層「對帳中」旗標，不建對帳旗標；機房設施供應商基準只讀 Wattonomics。")
hdr(CO, 4, ["讀取的層級與用途", "層級", "版本", "用在哪裡"])
CO["A5"] = "機房設施支出：冷卻（機櫃外）"; CO["B5"] = "Wattonomics"; CO["C5"] = "v0.5.3"; CO["D5"] = "Units 頁冷卻市場 → PL 頁液冷營收（FY2027–FY2029）"
CO["A6"] = "自建發電設備支出（表後發電）"; CO["B6"] = "Wattonomics"; CO["C6"] = "v0.5.3"; CO["D6"] = "Units 頁自建發電市場 → PL 頁燃料電池營收（FY2027–FY2029）"
CO["A7"] = "快照檔"; CO["B7"] = "wattonomics/data/wattonomics_snapshot_v0.5.3.json"; CO["C7"] = WSHA; CO["D7"] = "names.WIF_Spend_fac_cool_<年>、names.WIF_Spend_self_gen_<年>"
# 2026-12-17 Gemini S01-851-01：C8 的 Siliconomics 版號改讀快照（SILV），不再寫死
CO["A8"] = "AI 液冷市場（機櫃內）"; CO["B8"] = "Siliconomics"; CO["C8"] = f"{SILV}（names.SIF_LiqMkt_Base）"; CO["D8"] = "只用成長指數，且只在機櫃內占比 lc_in＞0 時進輸出（基準 lc_in＝0；Sens 10%／20%／30%）；占比未揭露，Assumed"
hdr(CO, 10, ["公司實績對層級隱含值", "FY2025", "FY2026", "說明", "", "單位／口徑", "來源與等級"])
CO["A11"] = "高力液冷營收（推導）"; CO["B11"] = "=Units!C9"; CO["C11"] = "=Units!D9"; CO["F11"] = "US$B；營收 × 熱能產品占比 × 液冷占熱能產品（Assumed）"; CO["G11"] = "Q 頁營收（Verified）× In 頁 phe、lcs（Assumed）÷ fx"
CO["A12"] = "Wattonomics 設施冷卻市場"; CO["B12"] = "=Units!C4"; CO["C12"] = "=Units!D4"; CO["F12"] = "US$B；機櫃外冷卻"; CO["G12"] = "Wattonomics v0.5.3（Derived）"
CO["A13"] = "高力液冷份額（÷ 冷卻市場）"; CO["B13"] = "=B11/B12"; CO["C13"] = "=C11/C12"; CO["F13"] = "%"; CO["G13"] = "Derived"
CO["A14"] = "高力燃料電池營收（推導）"; CO["B14"] = "=Units!C11"; CO["C14"] = "=Units!D11"; CO["F14"] = "US$B；營收 × 熱能產品占比 ×（1 − 液冷占熱能產品）（Assumed）"; CO["G14"] = "Q 頁（Assumed）"
CO["A15"] = "Wattonomics 自建發電設備支出"; CO["B15"] = "=Units!C5"; CO["C15"] = "=Units!D5"; CO["F15"] = "US$B"; CO["G15"] = "Wattonomics v0.5.3（Derived）"
CO["A16"] = "高力燃料電池份額（÷ 自建發電設備支出）"; CO["B16"] = "=B14/B15"; CO["C16"] = "=C14/C15"; CO["F16"] = "%；校準比例，非實際市占"; CO["G16"] = "Derived"
CO["A17"] = "高力營收年增"; CO["C17"] = "=a26_rev/a25_rev-1"; CO["F17"] = "%"; CO["G17"] = "Verified（FY2025）、Verified＋Assumed（FY2026 錨點）"
CO["A18"] = "Wattonomics 設施冷卻市場年增"; CO["C18"] = "=Units!D6"; CO["F18"] = "%"; CO["G18"] = "Derived"
CO["A19"] = "Wattonomics 自建發電市場年增"; CO["C19"] = "=Units!D7"; CO["F19"] = "%"; CO["G19"] = "Derived"
for c in ("B11", "C11", "B12", "C12", "B14", "C14", "B15", "C15"): CO[c].number_format = "#,##0.00"
for c in ("B13", "C13", "B16", "C16", "C17", "C18", "C19"): CO[c].number_format = "0.0%"
CO["A21"] = ('="解讀：高力 FY2026 營收成長 "&TEXT(C17,"0%")&"，遠高於 Wattonomics 設施冷卻市場成長 "&TEXT(C18,"0%")&" 與自建發電市場成長 "&TEXT(C19,"0%")&"；因此推導的份額由 FY2025 到 FY2026 大幅上升（液冷 "&TEXT(B13,"0.00%")&" 到 "&TEXT(C13,"0.00%")&"，燃料電池 "&TEXT(B16,"0.00%")&" 到 "&TEXT(C16,"0.00%")&"），'
             '反映高力在新平台與 Bloom 擴產中取得的份額提升。FY2027 起份額相對值（In 頁液冷與燃料電池各三格）基準 1.1–1.3，是個股假設，不寫回上游。"')
CO["A22"] = "Wattonomics 2030–2032 的新增容量下降（市場轉降），本模型 FY2030 起不讀市場，改用收斂法；建議 Wattonomics 補充設施端更換需求與自建發電的技術別（燃料電池、燃氣機、往復機）拆分，才能把高力燃料電池線直接掛到技術別市場。"
CO.column_dimensions["A"].width = 52; CO.column_dimensions["B"].width = 30; CO.column_dimensions["C"].width = 26; CO.column_dimensions["D"].width = 60
CO.column_dimensions["F"].width = 40; CO.column_dimensions["G"].width = 50

# ---------------- RevDCF ----------------
RV = wb.create_sheet("RevDCF")
RV["A1"] = "RevDCF — 反向檢驗：現價隱含的營收規模（情境 B 路徑；FY2027 起各年營收與現金流同乘一個倍數，其餘假設不變；閉式解，stub 期與淨現金視為不隨倍數縮放）"
RV["A2"] = "現價隱含企業價值＝現價 × 評價用股數 − 淨現金（滾到評價日）；倍數＝現價隱含企業價值 ÷ 模型情境 B 企業價值。"
RV["A4"] = "現金流折現法（情境 B 路徑）：現價隱含值與模型基準"
hdr(RV, 5, ["項目", "現價隱含", "模型基準"])
RV["A6"] = "企業價值（NT$B）"; RV["B6"] = f"=px*sh_v-Val!C{SDCF['ncr']}"; RV["C6"] = f"=Val!C{SDCF['ev']}"
RV["A7"] = "營收規模倍數（FY2027 起各年營收同乘；模型基準＝1）"; RV["B7"] = "=B6/C6"; RV["C7"] = 1
RV["A8"] = "FY2027 營收（NT$B）"; RV["B8"] = f"=B7*PL!{FC[2027]}{PB['B']['rev']}"; RV["C8"] = f"=PL!{FC[2027]}{PB['B']['rev']}"
RV["A9"] = "FY2029 營收（NT$B）"; RV["B9"] = f"=B7*PL!{FC[2029]}{PB['B']['rev']}"; RV["C9"] = f"=PL!{FC[2029]}{PB['B']['rev']}"
RV["A10"] = "FY2032 營收（NT$B）"; RV["B10"] = f"=B7*PL!{FC[2032]}{PB['B']['rev']}"; RV["C10"] = f"=PL!{FC[2032]}{PB['B']['rev']}"
RV["A11"] = "FY2027 營收年增（對 FY2026 錨點）"; RV["B11"] = f"=B8/a26_rev-1"; RV["C11"] = f"=C8/a26_rev-1"
RV["A12"] = "FY2026–FY2029 營收年均成長"; RV["B12"] = "=(B9/a26_rev)^(1/3)-1"; RV["C12"] = "=(C9/a26_rev)^(1/3)-1"
for rr_ in (6, 8, 9, 10): RV[f"B{rr_}"].number_format = "#,##0.00"; RV[f"C{rr_}"].number_format = "#,##0.00"
RV["B7"].number_format = "0.00"; RV["C7"].number_format = "0.00"
for rr_ in (11, 12): RV[f"B{rr_}"].number_format = "0.0%"; RV[f"C{rr_}"].number_format = "0.0%"
RV["A13"] = "現價隱含終值 EV／EBITDA（顯性期 FCFF 不變，只調終值現值至現價隱含企業價值）"
RV["B13"] = f"=Val!C{SDCF['mult']}*(B6-Val!C{SDCF['pvx']})/Val!C{SDCF['pvtv']}"; RV["C13"] = f"=Val!C{SDCF['mult']}"
RV["B13"].number_format = "0.0"; RV["C13"].number_format = "0.0"
RV["A14"] = ('="現價隱含企業價值約為模型情境 B 的 "&TEXT(B7,"0.00")&" 倍；這是現價隱含的營收規模（FY2027 "&TEXT(B8,"0.0")&" 十億元），不是模型值：模型 FY2027 營收 "&TEXT(C8,"0.0")&" 十億元（年增 "&TEXT(C11,"0%")&"）。'
             '差距來自折現率與終值：WACC "&TEXT(wacc,"0.0%")&"、情境 B 終值隱含 EV／EBITDA 約 "&TEXT(C13,"0.0")&" 倍，以及 FY2029 後成長能否延續（Wattonomics 基準下自建發電與冷卻市場在 FY2029 後轉降）；顯性期 FCFF 不變時，現價需要終值 EV／EBITDA 約 "&TEXT(B13,"0.0")&" 倍。"')
RV.column_dimensions["A"].width = 60; RV.column_dimensions["B"].width = 18; RV.column_dimensions["C"].width = 18

# ---------------- Recon ----------------
RC = wb.create_sheet("Recon")
RC["A1"] = "Recon — 對帳：本模型對公司指引、市場共識與 Bloom Energy 指引。共識與指引只作對照，不作校準；共識為 3Q26 財報前（stockanalysis 2026-10-02），本模型錨點已含 3Q 實績。"
hdr(RC, 3, ["對照項目", "本模型", "對照值", "差距", "單位", "口徑", "來源", "等級", "", "說明"])
RECS = [("FY2026 營收 vs 共識（財報前）", "=a26_rev", "=cons_rev26", "NT$B", "IFRS 合併營收", SA_FC, "Interested-party", "共識為 3Q 財報前；本模型已含前三季實績 94.7 億元，差距主要是 3Q、4Q 超預期"),
        ("FY2026 EPS vs 共識（財報前）", "=a26_eps", "=cons_eps26", "NT$", "基本 EPS", SA_FC, "Interested-party", "共識區間 18.01–23.08；本模型錨點在區間內或之上，見差距"),
        ("加權目標價 vs 市場共識目標價（財報前）", f"=Val!B{T['tpw']}", "=cons_tp", "NT$", "目標價", SA_FC, "Interested-party", "賣方共識（均值 1,823；區間 1,320–2,300）；只作對帳。共識為財報前（10 月初），當時股價高於 11-20 收盤"),
        ("Comparable 目標價（未調整）vs 市場共識目標價", f"=Val!B{T['comptp']}", "=cons_tp", "NT$", "目標價", SA_FC, "Interested-party", "—"),
        ("現價 ÷ FY2026 EPS（模型）vs 資料商前瞻 P/E（2026-11-09 頁面價 1,405）", "=px/a26_eps", "=cons_fpe", "x", "P/E", SA_ST, "Interested-party", "資料商前瞻 P/E 45.2（頁面價 1,405）隱含前瞻 EPS 約 31.1，約為本模型 FY2027 EPS 的量級；本列模型欄為現價 ÷ FY2026 錨點 EPS，兩者基期不同，只作量級對照"),
        ("FY2027 營收 vs 單一投顧預估（時報資訊 2026-12-01 轉述）", f"=PL!{FC[2027]}{PB['B']['rev']}", 23.327, "NT$B", "IFRS 合併營收（情境 B）", "時報資訊（wantrich）2026-12-01：投顧預估 2027 營收 233.27 億元（年增 65.4%）", "Interested-party", "單一投顧、非共識；3Q 財報後更新；本模型 FY2027 營收低於此預估"),
        ("FY2028 營收 vs 單一投顧預估（同上）", f"=PL!{FC[2028]}{PB['B']['rev']}", 33.139, "NT$B", "IFRS 合併營收（情境 B）", "同上：2028 營收 331.39 億元（年增 42.1%）", "Interested-party", "單一投顧；本模型 FY2028 市場轉為持平（Wattonomics 基準）故低於此預估"),
        ("FY2027 EPS vs 單一投顧預估（同上）", f"=PL!{FC[2027]}{PB['B']['eps']}", 35.14, "NT$", "基本 EPS（情境 B）", "同上：2027 EPS 35.14 元（原 31.42）", "Interested-party", "單一投顧"),
        ("FY2028 EPS vs 單一投顧預估（同上）", f"=PL!{FC[2028]}{PB['B']['eps']}", 48.77, "NT$", "基本 EPS（情境 B）", "同上：2028 EPS 48.77 元", "Interested-party", "單一投顧；與本模型差距即 Wattonomics 基準下市場持平的假設差"),
        ("燃料電池營收 ÷ Bloom Energy 營收指引（FY2026 4.4–4.6 十億美元，中位 4.5）", "=a26_fc/fx", 4.5, "US$B", "高力燃料電池推導營收（US$B）對 Bloom 營收指引中位數；下一欄為倍數對照", "Wattonomics 證據檔（wattonomics/data 快照）：Bloom Energy 2026 營收指引 4.4–4.6 十億美元", "Interested-party", "差距欄不適用（量級比較）；Bloom 指引只作對帳，不進模型；高力燃料電池營收約為 Bloom 營收的百分之幾，與 Bloom 向高力採購的熱組件占比相容（公司：Hot Box 供應占 Bloom 比重 50% 以上，Interested-party）")]
for i, (lab, mdl, ref, unit, kou, src, tag, note) in enumerate(RECS, 4):
    RC.cell(i, 1, lab); RC.cell(i, 2, mdl).number_format = "#,##0.00"; c = RC.cell(i, 3, ref); c.number_format = "#,##0.00"
    if not (isinstance(ref, str)): c.font = BLUE
    RC.cell(i, 4, f"=B{i}/C{i}-1").number_format = "+0.0%;-0.0%;0.0%"; RC.cell(i, 5, unit); RC.cell(i, 6, kou); RC.cell(i, 7, src); RC.cell(i, 8, tag); RC.cell(i, 10, note)
RECN = 3 + len(RECS)
RC.cell(RECN + 2, 1, "資料商與公司原文的差異（公司原文優先；資料商只作交叉核對）").font = BOLD
hdr(RC, RECN + 3, ["項目", "玩股網（轉載財報）", "stockanalysis", "差距", "單位", "口徑", "來源", "等級", "", "說明"])
for k, (lab, co, ya, note) in enumerate((("FY2025 營收", 6.580623, 6.581, "吻合"), ("FY2025 稅後淨利", 0.829546, 0.8295, "吻合"), ("FY2024 營收", 4.003440, 4.003, "吻合"), ("FY2023 營收", 4.325671, 4.326, "吻合"),
                                          ("FY2025 折舊攤銷（現金流量表）", 0.19458, 0.19458, "同一來源"), ("1–3Q26 稅後淨利（玩股網加總 vs 理財周刊）", 1.336621, 1.337, "吻合（理財周刊 13.37 億元）")), RECN + 4):
    RC.cell(k, 1, lab); a = RC.cell(k, 2, co); b = RC.cell(k, 3, ya); a.font = BLUE; b.font = BLUE
    a.number_format = "#,##0.000"; b.number_format = "#,##0.000"
    RC.cell(k, 4, f"=C{k}/B{k}-1").number_format = "+0.0%;-0.0%;0.0%"; RC.cell(k, 5, "NT$B"); RC.cell(k, 6, "IFRS 合併")
    RC.cell(k, 7, "玩股網損益表（千元）；stockanalysis 財報頁（百萬元；2026-11-11）；理財周刊 2026-11-13"); RC.cell(k, 8, "Verified"); RC.cell(k, 10, note)
_mr = RECN + 4 + 6 + 1
RC.cell(_mr, 1, "方法判斷題（待決策者；均不改基準；詳見 README 頁）").font = BOLD
for _i, _t in enumerate([
        "A. FY2030–FY2032 不讀上游：Wattonomics 2032 ÷ 2029 約 −37%，本模型用收斂法；若改為跟隨 Wattonomics，加權目標價約 500–510（獨立核對者估算，未納入基準）。",
        "B. 機櫃內占比 lc_in：基準 0；Sens 案例 10%／20%／30% 見 Sens 頁組合案例；評等要在占比約 70% 以上才由放空轉中立（整本重算試算：50% 時加權目標價 657、−28.9%；70% 時 694、−24.8%）。份額不寫回上游（Siliconomics 市占表殘差已含高力）。",
        "C. DCF 約為 Comparable 的 0.5 倍：主因 RONIC＝WACC 與 g＝rf（受無風險利率封頂）；同業 P/E 法隱含高於 WACC 的長期報酬；DCF 權重案例見 Sens。",
        "E. β 單一來源：基準用產業 β（不含高力自身 β 1.68，資料商）；納入自身 β 並取中位數，β 約 1.39、加權目標價約 −3%（核對者估算，未納入基準）。"], 1):
    RC.cell(_mr + _i, 1, _t)
RC.column_dimensions["A"].width = 54
for c in "BCDE": RC.column_dimensions[c].width = 14
RC.column_dimensions["G"].width = 70; RC.column_dimensions["J"].width = 70

# ---------------- Sources ----------------
SO = wb.create_sheet("Sources"); SO["A1"] = "來源（公司財報科目＝公開資訊觀測站與其轉載頁；法說與簡報內容取自媒體與 AI 整理摘要，標 Interested-party；賣方與資料商只作交叉核對與對帳）"; SO["A1"].font = BOLD
for i, (a, b) in enumerate((
        ("[Verified] 公開資訊觀測站：上市公司資產負債表 115 年第 3 季（股本、庫藏股、權益；TWSE OpenAPI t187ap07_L_ci，出表日 1151205）", "https://openapi.twse.com.tw/v1/opendata/t187ap07_L_ci"),
        ("[Verified] MoneyDJ 資產負債表季表（合併，百萬元；2026.3Q）：現金、借款、租賃、非營業投資、非控制權益", "https://concords.moneydj.com/z/zc/zcp/zcpa/zcpa.djhtm?a=8996"),
        ("[Verified] 玩股網損益表季表（合併，千元；2023Q1–2026Q3）", "https://www.wantgoo.com/stock/8996/financial-statements/income-statement"),
        ("[Verified] Yahoo 奇摩股市月營收（2026/01–2026/10）", "https://tw.stock.yahoo.com/quote/8996/revenue"),
        ("[Verified] 理財周刊 2026-11-13：3Q26 與前三季損益、EPS", "https://www.moneyweekly.com.tw/_Article?AID=262060"),
        ("[Interested-party] 富果直送：高力 2026-12-02 法說會備忘錄（AI 整理摘要，非公司簡報原文）", "https://blog.fugle.tw/post/earnings-call-8996-2026-12-02"),
        ("[Interested-party] 富果直送：高力 2026-03-10 法說會備忘錄（AI 整理摘要）", "https://blog.fugle.tw/post/earnings-call-8996-2026-03-10"),
        ("[Interested-party] MoneyDJ 2026-10-02：高雄橋科廠、產能、客戶換代；MoneyDJ 理財網高力百科（2025 年產品別比重）", "https://www.moneydj.com/kmdj/news/newsviewer.aspx?a=ea8dd226-f98d-4d68-8f68-980069af5815；https://www.moneydj.com/kmdj/wiki/wikiviewer.aspx?keyid=d0b2048a-f12b-48d9-81b0-13e16bdcd9ba"),
        ("[Interested-party] 工商時報 2024-06：高力 In-Rack 250kW 機櫃式 CDU 與 CDM（機櫃內液冷產品；無營收拆分）；refindustry Computex 2025：高力 D2C In-Rack CDU、MGX 機架分歧管", "https://www.ctee.com.tw/news/20240604700492-431202；https://refindustry.com/news/news-events/kaori-thermal-showcased-liquid-cooling-solutions-for-ai-servers-at-computex-2025/"),
        ("[Interested-party] uanalyze 高力 CB 40 億元；工商時報 2026-09-17", "https://uanalyze.com.tw/articles/4722755687；https://www.ctee.com.tw/news/20260917701070-430205"),
        ("[Derived] Wattonomics v0.5.3 快照：機房設施支出（冷卻）、自建發電設備支出；Bloom Energy 營收指引證據（Interested-party）", "wattonomics/data/wattonomics_snapshot_v0.5.3.json（sha256 " + WSHA + "）"),
        ("[Interested-party] stockanalysis.com：共識（預測頁 2026-10-02）、統計頁（2026-11-09）、財報頁與現金流量表；同業 Forward PE 各頁（Val 頁 0.2 表）", "https://stockanalysis.com/quote/tpe/8996/forecast/"),
        ("[Verified] 時報資訊（wantrich）2026-02-26：董事會決議 FY2025 現金股利每股 4.6 元、除息日 2026-03-27", "https://wantrich.chinatimes.com/news/20260226900718-420101"),
        ("[Verified] 價格：2026-11-20 收盤（Yahoo Finance 日線；工作單 20261207_新增兩家）", "markets/invest_map/data/closes_extra_20261207_new2.csv；markets/prices/anchor_20261120.csv"),
        ("[Assumed] 液冷與燃料電池營收拆分（lcs）、板式熱交換器占比（phe_26）、CB 轉換價：公司未揭露", "本模型假設；見 In 頁與 README 資料缺口")), 3):
    SO.cell(i, 1, a); SO.cell(i, 2, b)
SO.column_dimensions["A"].width = 120; SO.column_dimensions["B"].width = 110

exec(open(os.path.join(HERE, "build_part3.py"), encoding="utf-8").read())
