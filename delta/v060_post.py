# 台達電 v0.6.0（2026-12-25）後處理：少數股權改為 DCF 口徑、非液冷基礎設施成長改由公司占比推導、同業與共識 EPS 改最近財報後的未來 12 個月。
# build_delta.py 在 px1120_post.apply 之後、每週換價掛鉤之前呼叫 apply(wb, P56, PB, FC)。共用模組 tools/fcff_dcf.py 不改；每股價值公式在此改寫。
import re
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName

VER, BUILT = "0.6.0", "2026-12-25"
BLUE, BOLD, HDR = Font(color="0000FF"), Font(bold=True), PatternFill("solid", fgColor="DDEBF7")
NOTE = ("(1) 少數股權改用 DCF 口徑：扣的部分與自己持有的部分用同一個 DCF 價值，少數股東占稅後獲利約 11.6%（舊版扣台達泰國市價，等於用約 50 倍本益比扣、自己的 62.2% 卻只用約 12 倍算）；兩邊都用市價的結果並列在 Val 第 0.6 節。"
        "(2) 基礎設施非液冷的成長由固定 9／7／6% 改為公式：約一半是資料中心業務（公司：資料中心相關營收近五成，扣掉 AI 電源與液冷），隨部署 GW 成長，其餘每年 4%。"
        "(3) 同業（含光寶科）與本公司共識的前瞻 EPS 都用 3Q26 財報後的未來 12 個月；本公司 EPS 取目標時點（現價日＋12 個月）起算的未來 12 個月。(4)「AI 相關約一半」釐清為整個資料中心業務（AI 電源＋液冷＋不斷電等），不必重新校準份額")


def apply(wb, P56, PB, FC):
    full = "RevDCF" in wb.sheetnames   # 兩讀數快照（COORD_RUN）沒有 RevDCF 頁：只做會影響目標價的改寫，跳過文字與反向 DCF
    IN, V, D, SE, RD, PL = (wb[n] for n in ("In", "Val", "DCF", "Sens", "README", "PL")); RV = wb["RevDCF"] if full else None
    row = lambda ws, p, r0=1: next(r for r in range(r0, ws.max_row + 1) if isinstance(ws.cell(r, 1).value, str) and ws.cell(r, 1).value.strip().startswith(p))
    ink = {IN.cell(r, 1).value: r for r in range(4, IN.max_row + 1) if IN.cell(r, 1).value}
    # ---- In：新增輸入（接在最後，不位移既有列） ----
    r = IN.max_row + 2
    IN.cell(r, 1, "N. v0.6.0 新增：少數股權的 DCF 口徑、非液冷基礎設施成長的組成").font = BOLD; r += 1
    MV = "173.5*12.47381614*33.026/33.942"
    for key, item, unit, lo, b, hi, tag, s1, s2 in (
            ("mi_p", "少數股東占合併稅後獲利的比例（DCF 每股價值＝股權總值 ×（1−本值）÷ 股數）", "%", 0.10, "=1-nir_f/(1-tax_w)", 0.13, "Derived", "＝1 − 歸屬母公司淨利占稅前比例 ÷（1 − 稅率）", "公司實績：2024 年 12.9%、2025 年 11.5%、2026 年約 11.3%"),
            ("thai_mv", "台達泰國總市值（只用於並列讀法「兩邊都用市價」）", "NT$B", None, "=" + MV, None, "Derived", "台達泰國（DELTA.BK）收盤 × 實收 12,473,816,140 股 × 匯率；每週換價一起更新", "台達電集團持股 62.2%、少數股東 37.8%"),
            ("dc_26", "資料中心相關業務占 2026 年營收（公司：近五成）", "%", 0.46, 0.49, 0.52, "Interested-party", "3Q26 法說（2026-10-29，自由財經轉述）：資料中心相關合計近五成；含 AI 電源約 25%、液冷約 13%、其餘為不斷電與電力設備", "管理層說法；「AI 相關約一半」是這個口徑"),
            ("inf_dc", "非液冷基礎設施中的資料中心業務占比", "%", 0.35, "=(dc_26-ai_26-lc_26)/(s26_inf-lc_26)", 0.65, "Derived", "＝（資料中心占比 − AI 電源 − 液冷）÷（基礎設施 − 液冷），皆 2026 年占營收", "其餘為通訊電源、樓宇自動化、儲能"),
            ("g_infx", "非液冷基礎設施中其餘業務的年增", "%", 0.02, 0.04, 0.06, "Assumed", "沒有公司數字；比照非 AI 電源的 3–5%", "—")):
        for c, v in enumerate((key, item, unit, lo, b, hi, tag, s1, s2), 1):
            if v is not None: IN.cell(r, c, v)
        for c in (4, 5, 6):
            if isinstance(IN.cell(r, c).value, float): IN.cell(r, c).font = BLUE
            IN.cell(r, c).number_format = "0.0%" if unit == "%" else "#,##0.0"
        wb.defined_names[key] = DefinedName(key, attr_text=f"In!$E${r}")
        if lo is not None: wb.defined_names[key + "_lo"] = DefinedName(key + "_lo", attr_text=f"In!$D${r}"); wb.defined_names[key + "_hi"] = DefinedName(key + "_hi", attr_text=f"In!$F${r}")
        ink[key] = r; r += 1
    m = ink["mi_v"]
    IN.cell(m, 2, "少數股權（市價；v0.6.0 起只用於 WACC 的權重與並列讀法，不再從每股價值扣）")
    IN.cell(m, 9).value = "v0.6.0：DCF 改用少數股東占獲利比例（N 節）扣少數股權，兩邊同口徑；本值保留作市價對照。" + str(IN.cell(m, 9).value)
    gw = PB["B"]["gw"]
    for y, (lo, hi) in {27: (0.09, 0.25), 28: (0.07, 0.12), 29: (0.0, 0.06)}.items():
        k = ink[f"g_inf{y}"]; c, p = FC[2000 + y], FC[1999 + y]
        IN.cell(k, 4).value, IN.cell(k, 6).value = lo, hi
        IN.cell(k, 5).value = f"=inf_dc*(PL!{c}{gw}/PL!{p}{gw}-1)+(1-inf_dc)*g_infx"; IN.cell(k, 5).font = Font()
        IN.cell(k, 7).value = "Derived"
        IN.cell(k, 8).value = "＝非液冷基礎設施中的資料中心占比 × 部署 GW 年增（基準情境，讀上游）＋其餘 × 4%（N 節）；舊值 9／7／6% 沒有用到公司「資料中心近五成」的說法"
    # ---- DCF 每股價值：扣少數股權改用比例 ----
    n = 0
    for ws in (D, SE):
        for rw in ws.iter_rows():
            for c in rw:
                v = c.value
                if isinstance(v, str) and v.startswith("=") and ")/sh_v)" in v:
                    c.value = v.replace(")/sh_v)", ")*(1-mi_p)/sh_v)").replace("-lease_v-mi_v)", "-lease_v)"); n += 1
    for rw in (RV.iter_rows() if full else ()):
        for c in rw:
            v = c.value
            if isinstance(v, str) and v.startswith("=(SUMPRODUCT(") and ")/sh_v" in v:
                c.value = v.replace(")/sh_v", ")*(1-mi_p)/sh_v"); n += 1
    assert n >= (60 if full else 20), n
    for rr in range(1, D.max_row + 1):
        a = D.cell(rr, 1).value
        if isinstance(a, str) and a.startswith("每股價值（評價日）"):
            D.cell(rr, 1).value = "每股價值（評價日）＝MAX(0,(EV＋淨現金與投資＋stub 期 FCFF − stub 期已宣告股利) ×（1 − 少數股東占比）÷ 股數)"
        if isinstance(a, str) and a.startswith("檢查：淨現金與投資"):
            f = D.cell(rr, 3).value; assert f.startswith("=dcf_nc-("), f[:40]
            D.cell(rr, 3).value = f.replace("=dcf_nc-(", "=dcf_nc-mi_v-(", 1)
            D.cell(rr, 1).value = "檢查：淨現金與投資（不扣少數股權）− 少數股權市價 − 資產負債表科目（應為 0）"
    nc = row(V, "＋淨現金與投資")
    V.cell(nc, 1).value = "＋淨現金與投資（現金＋有價證券＋權益投資 − 債務 − 租賃；少數股權改在每股價值按獲利占比扣）"
    for c in "BCD": V[f"{c}{nc}"] = V[f"{c}{nc}"].value.replace("-mi_v", "")
    sv = row(V, "評價用稀釋股數", nc)
    V.cell(sv, 5).value = "每股價值＝（EV＋淨現金＋stub）×（1 − 少數股東占獲利比例）÷ 股數"
    ev, ncr, v12 = row(V, "企業價值 EV", nc - 8), row(V, "淨現金滾到評價日", nc), row(V, "DCF 情境價值推到 12 個月後", nc)
    if not full: return f"v060_post（兩讀數快照）：改寫每股價值公式 {n} 格"
    er = row(RV, "支持現價所需的企業價值 EV")
    RV.cell(er, 2).value = f"=B{er - 3}*B{er - 1}/(1-mi_p)-B{er - 2}"; RV.cell(er, 3).value = "＝每股價值 × 股數 ÷（1 − 少數股東占比）− 淨現金"
    RV.cell(er - 2, 3).value = "Val 頁 DCF 彙總「淨現金滾到評價日」情境 B 欄（不扣少數股權）"
    # ---- Val 0.6：少數股權兩種一致算法並列 ----
    tpw, dcf = row(V, "目標價（DCF 與 Comparable 加權）"), row(V, "DCF 目標價（情境加權）")
    q = V.max_row + 2
    V.cell(q, 1, "0.6 少數股權：扣的部分與自己持有的部分用同一把尺（兩種一致算法並列；基準採算法一）").font = BOLD
    for j, h in enumerate(("項目", "A（樂觀）", "B（基準）", "C（保守）", "說明"), 1):
        c = V.cell(q + 1, j, h); c.font = BOLD; c.fill = HDR
    def put(k, lab, fs, fmt, note):
        V.cell(q + k, 1, lab); V.cell(q + k, 5, note)
        for c, f in zip("BCD", fs):
            if f: V[f"{c}{q + k}"] = f; V[f"{c}{q + k}"].number_format = fmt
    eq = lambda c: f"({c}{ev}+{c}{ncr})"
    put(2, "合併股權價值（扣少數股東前；NT$B）", [f"={eq(c)}" for c in "BCD"], "#,##0", "EV＋淨現金滾到評價日")
    put(3, "算法一（基準）：扣掉的少數股權（NT$B）", [f"=mi_p*{eq(c)}" for c in "BCD"], "#,##0", "少數股東占獲利比例 × 合併股權價值；兩邊都用 DCF")
    put(4, "對照：少數股權市價（NT$B）", ["=mi_v"] * 3, "#,##0", "舊版扣這個數：台達泰國少數 37.8% × 市值＋其餘子公司帳面")
    put(5, "算法二：兩邊都用市價，每股價值推到 12 個月後（NT$）", [f"=MAX(0,({eq(c)}*(1-mi_p/0.378)+(1-0.378)*thai_mv-(mi_v-0.378*thai_mv))/sh_v)*(1+ke)^t_tgt-dps_tgt" for c in "BCD"], "#,##0", "台達泰國以外用 DCF，加上自己持有的 62.2% 市值，再扣其餘子公司帳面少數股權；少數股東獲利全部視為台達泰國（近似）")
    put(6, "算法二：DCF 目標價（情境加權）", ["=" + "+".join(f"tp_w{s}*{c}{q + 5}" for s, c in zip("ABC", "BCD")), None, None], "#,##0", "")
    put(7, "算法二：加權目標價", [f"=tp_w_dcf*B{q + 6}+(1-tp_w_dcf)*tp_comp_adj", None, None], "#,##0", "台達泰國流通量小、倍數高，直接引進會讓目標價跟著泰股走，所以只並列")
    put(8, "算法二：相對現價", [f"=B{q + 7}/px-1", None, None], "+0.0%;-0.0%", "")
    put(9, "算法一（基準）：加權目標價", [f"=B{tpw}", None, None], "#,##0", "即第 0 節目標價")
    put(10, "只看 DCF：相對現價", [f"=B{dcf}/px-1", None, None], "+0.0%;-0.0%", "兩種方法各自的結論")
    put(11, "只看同業（調整後）：相對現價", ["=tp_comp_adj/px-1", None, None], "+0.0%;-0.0%", "")
    wb._v060 = {"q": q}
    # ---- README ----
    a1 = RD["A1"].value; old = "個股模型 v0.5.9（"; assert old in a1
    a1 = re.sub("　20\\d\\d-\\d\\d-\\d\\d", "　" + BUILT, a1.replace(old, f"個股模型 v{VER}（", 1), count=1)
    RD["A1"].value = a1 + f"；v{VER}（{BUILT}）：" + NOTE
    rv = RD.cell(wb._v056["RM"]["ver"], 1); assert rv.value.startswith("v0.5.9"), rv.value[:30]
    rv.value = f"v{VER}（{BUILT}）：" + NOTE + "。前一版：" + rv.value
    for rr in range(1, RD.max_row + 1):
        v = RD.cell(rr, 1).value
        if not isinstance(v, str): continue
        if v.startswith('="重點觀察 1：'):
            RD.cell(rr, 1).value = v.replace("2026-11-13", "2026-11-20")
        if v.startswith("情境對應：A＝樂觀"):
            RD.cell(rr, 1).value = '="情境對應：A＝樂觀（原始顆數）、B＝基準（CY2028 顆數 ×"&TEXT(um28_B,"0.000")&"、CY2029 ×"&TEXT(um29_B,"0.000")&"）、C＝保守（×"&TEXT(um28_C,"0.000")&"、×"&TEXT(um29_C,"0.000")&"），係數讀上游。三情境在 FY2028 前相同；差異來自 FY2028 之後。"'
        elif v.startswith("重點觀察 2："):
            RD.cell(rr, 1).value = f'="重點觀察 2：情境 B 的 EPS：FY2026 "&TEXT(PL!{FC[2026]}{PB["B"]["eps"]},"0.0")&" 元、FY2027 "&TEXT(PL!{FC[2027]}{PB["B"]["eps"]},"0.0")&" 元、FY2028 "&TEXT(PL!{FC[2028]}{PB["B"]["eps"]},"0.0")&" 元；4Q26 假設季增 10%、毛利率 34.5%（公司：4Q 營收一定高於 3Q、毛利率不會比 3Q 差）。"'
        elif v.startswith("重點觀察 3：待查"):
            RD.cell(rr, 1).value = "重點觀察 3：已結案：法說稱「AI 相關營收約占一半」，指的是整個資料中心業務（AI 電源約 25%、液冷約 13%，其餘是不斷電與電力設備）；本模型的 26% 與 12.5% 是其中兩塊，口徑相符，不必重新校準份額。其餘約 11% 用來推導非液冷基礎設施的成長（In 頁 N 節）。"
        elif v.startswith('="重點 7｜'):
            RD.cell(rr, 1).value = (f'="重點 7｜少數股權改用同一把尺（v0.6.0）：少數股東約占稅後獲利 "&TEXT(mi_p,"0.0%")&"，基準情境扣 "&TEXT(Val!C{q + 3}*10,"#,##0")&" 億元；舊版扣市價 "&TEXT(mi_v*10,"#,##0")&" 億元，等於用約 50 倍本益比扣少數股東、自己持有的六成卻用 DCF 的十多倍算。'
                                    f'兩邊都改用市價時，加權目標價約 "&TEXT(Val!B{q + 7},"#,##0")&" 元（"&TEXT(Val!B{q + 8},"+0.0%;-0.0%")&"）。"')
    for ws in (V, PL, D, SE):
        for rw in ws.iter_rows():
            for c in rw:
                v = c.value
                if isinstance(v, str) and not v.startswith("="):
                    w = v.replace("CY2028 顆數 ×0.8、CY2029 ×0.85", "CY2028、CY2029 顆數打折（係數見輸入表）").replace("CY2028–29 顆數 ×0.6", "CY2028–29 顆數打折更多（係數見輸入表）").replace("CY2028 ×0.8、CY2029 ×0.85", "CY2028、CY2029 顆數打折（係數見輸入表）")
                    if w != v: c.value = w
    return f"v060_post：改寫每股價值公式 {n} 格；README 版本 v{VER}"
