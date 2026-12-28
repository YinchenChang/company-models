"""NVIDIA 個股閱讀頁 v2.0（從底層資料重做）。
資料：company-models nvidia/dist 的個股模型活頁簿（計算程式輸出），與 siliconomics/data/baseline_status.json。
不讀任何舊 HTML、html.json、版面程式。用法：python3 nvidia.py 輸出.html 清單.json"""
import json, sys, statistics
import lib
from stocklib import *

P = "NVIDIA"
wb = WB(P, "nvidia/dist/*NVIDIA個股模型_v*.xlsx")
N, S = wb.n, wb.s
ST = json.load(open(REPO + "/siliconomics/data/baseline_status.json"))
SILV = "Siliconomics " + ST["source"].split("_")[-1].replace(".xlsx", "")

# ───────── 基本數字 ─────────
px = N("橫幅", "現價", "Val", "B57")
px_label = S("橫幅", "現價標籤", "Val", "A57")           # 現價（2026-12-11 收盤）
px_date = px_label.split("（")[1].split(" ")[0]
tp = N("橫幅", "加權目標價", "Val", "B40")
up = N("橫幅", "上檔空間", "Val", "B43")
rate = S("橫幅", "投資建議", "Val", "B179")
assert rate == rating(up)
tp_dcf = N("估值", "DCF 目標價", "Val", "B214")
tp_cadj = N("估值", "Comparable 目標價（調整後）", "Val", "B215")
tp_craw = N("估值", "Comparable 目標價（未調整）", "Val", "B216")
tp_cons = N("估值", "市場共識目標價", "Val", "B218")
w_dcf = N("估值", "DCF 權重", "In", "E165")
rm = N("估值", "相對倍數調整係數", "Val", "B198")
rm_now = N("估值", "現行相對倍數", "Val", "B205")
pe_peer = N("估值", "同業前瞻本益比中位數", "Val", "B33")
eps_ntm = N("估值", "12 個月後前瞻 EPS（情境加權）", "Val", "B35")
pe_now = N("估值", "現價 ÷ 12 個月前瞻 EPS", "Val", "B204")
tp_alt = N("對帳", "另一側讀數加權目標價", "Coord", "C32")
up_alt = N("對帳", "另一側讀數上檔空間", "Coord", "C33")
dcf_alt = N("對帳", "另一側讀數 DCF 目標價", "Coord", "C30")
build_id = S("資料狀態", "build_id", "Sens", "D984")
status = S("資料狀態", "模型狀態", "Sens", "D983")
ver = build_id.split("-")[1]

def U(v):  # 相對現價
    return v / px - 1


flip = reg(P, "橫幅", "評等升一級的加權目標價（現價 ×1.25）", px * 1.25, "本頁計算：Val!B57 × 1.25")


mix = lambda k: w_dcf * tp_dcf + (1 - w_dcf) * pe_peer * k * eps_ntm      # 倍數比 k（同業＝1）→ 加權目標價
rm_h = N("圖1", "過去十年的倍數比（只作對照）", "Val", "D198")
tp_hist = N("圖1", "倍數比回到過去十年的加權目標價", "Sens", "E990")
tp_ly = N("圖1", "倍數比用最近一年的加權目標價", "Sens", "C990")
assert rm == 1 and abs(mix(rm_h) / tp_hist - 1) < 1e-6 and abs(mix(rm) / tp - 1) < 1e-6
k_up = N("圖1", "升為買進的倍數比", "Recon", "B48")
k_sb = reg(P, "圖1", "升為強力買進的倍數比", ((px * 1.5 - w_dcf * tp_dcf) / (1 - w_dcf)) / (pe_peer * eps_ntm), "本頁計算：加權目標價＝現價 ×1.5 時的倍數比")
gap = reg(P, "圖1", "距買進門檻（百分點）", (0.25 - up) * 100, "本頁計算：25% − Val!B43")
px_buy = reg(P, "圖1", "升為買進的股價跌幅", tp / 1.25 / px - 1, "本頁計算：Val!B40 ÷ 1.25 ÷ Val!B57 − 1")
tp_u11 = N("圖1", "顆數 ×1.1", "Sens", "E996")
du_buy = reg(P, "圖1b", "升為買進需要的顆數增幅", 0.1 * (1.25 * px - tp) / (tp_u11 - tp), "本頁計算：由顆數 ×1.1 案線性內插")
shr = {}
for _k, _h in (("緩降", "NVIDIA 占比緩降"), ("快速下降", "NVIDIA 占比快速下降")):
    _r = next(int(c[1:]) for (s, c), v in wb.cells.items() if s == "Sens" and c[0] == "A" and c[1:].isdigit() and isinstance(v, str) and v.startswith(_h))
    shr[_k] = (N("占比風險", f"{_k} 目標價", "Sens", f"B{_r}"), N("占比風險", f"{_k} 上檔", "Sens", f"C{_r}"), S("占比風險", f"{_k} 評等", "Sens", f"F{_r}"), N("占比風險", f"{_k} DCF", "Sens", f"D{_r}"), _r)
    assert shr[_k][2] == rating(shr[_k][1])
SHARE30 = tuple(reg(P, "占比風險", f"2030 年占比另行估計（{n}）", v, "2026-12-28 買家別推算報告（假設，不在模型裡）") for n, v in (("基準", 0.48), ("低", 0.40), ("高", 0.55)))   # 2030 年 NVIDIA 金額占比的另行估計（專案報告 2026-12-28；買家別推算，多為假設）；不進模型
sh28, sh29 = (N("占比風險", f"模型平台表的 NVIDIA 金額占比 {y}", "Units", c) for y, c in (("CY2028", "E32"), ("CY2029", "F32")))
HC = "DEFGHIJKLM"; YRS = [str(y) for y in range(2017, 2027)]
r_last = reg(P, "圖1", "最近一年倍數比（市場共識口徑）", wb.raw("Val", "M185") / statistics.median(wb.raw("Val", f"M{r}") for r in range(186, 191)), "本頁計算：Val!M185 ÷ Val!M186:M190 的中位數")
judge(rate == "中立" and up < 0.25 and gap < 5 and rating(U(tp_hist)) == "強力買進" and rating(U(tp_dcf)) == "放空" and tp_dcf < px, f"頁首「中立但貼近買進界線、回到歷史溢價是強力買進、只看現金流是放空」：現在是 {rate}（距界線 {gap:.1f}）、{rating(U(tp_hist))}、{rating(U(tp_dcf))}")

# ───────── 1 命題與核心問題 ─────────
cases = [
    ("模型基準（與同業相同的本益比）", tp, "Val!B40"),
    ("營收校準缺口全額延續（前一版的做法）", N("圖1", "校準缺口全額延續案", "Sens", "C1018"), None),
    ("出貨量多一成", tp_u11, None),
    ("出貨量少一成", N("圖1", "顆數 ×0.9", "Sens", "C996"), None),
    ("出貨量改用資料中心層讀數", tp_alt, None),
    ("執行長異動兩項保守假設同時成立", N("圖1", "兩案同時成立", "Sens", "C1076"), None),
    ("NVIDIA 占比緩降（2028、2029 年顆數少 7%、13%）", shr["緩降"][0], None),
    ("NVIDIA 占比快速下降（少 20%、30%）", shr["快速下降"][0], None),
    ("倍數比回到過去十年的水準", tp_hist, None),
    ("倍數比用最近一年的比值", tp_ly, None),
    ("同業比較的倍數比停在現況", reg(P, "圖1", "倍數比停在現況的加權目標價", w_dcf * tp_dcf + (1 - w_dcf) * pe_peer * rm_now * eps_ntm, "本頁計算：In!E165 × Val!B214 ＋（1 − In!E165）× Val!B33 × Val!B205 × Val!B35"), None),
    ("只看現金流折現", tp_dcf, None),
    ("只看現金流折現＋資料中心層讀數", dcf_alt, None),
]
c1_items = [(nm, v) for nm, v, _ in cases]
c1_rates = [rating(U(v)) for _, v, _ in cases]
c1_rows = [[esc(nm), fmt(v, 2), spct(reg(P, "圖1", f"{nm} 上檔", U(v), "本頁計算：目標價 ÷ Val!B57 − 1")), f'<span style="color:{RCOL[r]};font-weight:650">{r}</span>'] for (nm, v, _), r in zip(cases, c1_rates)]
units_dn = N("圖1", "另一側讀數顆數相對現行 FY2028", "Coord", "D14")
dS = [N("圖1", f"現金流折現 {n} 情境每股（12 個月後）", "Val", f"{c}20") for n, c in zip(["樂觀", "基準", "保守"], "BCD")]
cmp_raw = reg(P, "圖1", "同業比較：與同業同倍數", pe_peer * eps_ntm, "本頁計算：Val!B33 × Val!B35")
cmp_now = reg(P, "圖1", "同業比較：倍數比停在現況", pe_peer * rm_now * eps_ntm, "本頁計算：Val!B33 × Val!B205 × Val!B35")
ways0 = [("現金流折現：樂觀情境", dS[0]), ("現金流折現：基準情境", dS[1]), ("現金流折現：保守情境", dS[2]), ("同業比較：倍數比停在現況", cmp_now), ("同業比較：與同業同倍數（模型採用）", cmp_raw), ("模型目標價（兩法加權）", tp), ("對照：倍數比回到過去十年", tp_hist)]
tp_now = next(v for n, v, _ in cases if n.startswith("同業比較的倍數比停在現況"))
cmp_hist = reg(P, "圖1", "同業比較：回到歷史溢價", pe_peer * rm_h * eps_ntm, "本頁計算：Val!B33 × Val!D198 × Val!B35")
n_dcf_up = sum(1 for v in dS if v > px)
c0 = card("c0", "圖 1｜本頁最重要的一張", f"為什麼是{rate}，離買進又這麼近？",
          f"<b>兩個方法方向相反，平均起來剛好在買進界線下方。</b>現金流折現三個情境加權只有 {fmt(tp_dcf, 0)} 美元（{spct(U(tp_dcf), 0)}），三個情境裡只有 {n_dcf_up} 個高於現價；同業比較用和同業一樣的本益比，是 {fmt(cmp_raw, 0)} 美元（{spct(U(cmp_raw), 0)}）。兩法各半是 {fmt(tp, 1)} 美元（{spct(up)}），<b>離買進門檻 +25% 只差 {fmt(gap, 1)} 個百分點</b>：股價再跌 {pct(-px_buy, 1)}，或我們把採用的倍數比由 1 調到 {fmt(k_up, 2)}，就會變成買進。",
          hbar_chart(ways0, "美元", colors=[RCOL[rating(U(v))] for _, v in ways0], ref=(px, f"現價 {fmt(px, 2)}"), ml=300),
          f"現金流折現是各情境推到 12 個月後的每股價值（折現率 {pct(wb.raw('Val', 'B9'), 1)}）。同業比較＝同業前瞻本益比中位數 {fmt(pe_peer, 1)} 倍 × 倍數比 × 12 個月後前瞻每股盈餘；倍數比分別取 1（與同業同價）、{fmt(rm_now, 2)}（現況，用模型自己的每股盈餘）；最後一列是把倍數比換成過去十年的 {fmt(rm_h, 2)}（只作對照，兩種口徑不能直接相除）。長條顏色＝該數字對現價的評等。",
          "Val!B20:D20、B33、B35、B205、B198、D198、B215、B40；Sens!E990；Recon!B48；現價 Val!B57。")
c1 = card("c1", "圖 1b", "什麼會改變評等：量，還是倍數？",
          f"<b>兩者都會。</b>模型採用的倍數比調到 {fmt(k_up, 2)} 就是買進，到 {fmt(k_sb, 2)} 是強力買進；用過去十年的 {fmt(rm_h, 2)} 是 {fmt(tp_hist, 0)} 美元。但最近一年的實際倍數比只有 {fmt(r_last, 2)}（兩邊都用市場共識的每股盈餘），照它算是 {fmt(tp_ly, 0)} 美元（{spct(U(tp_ly), 0)}，{rating(U(tp_ly))}）。量多一成是 {fmt(tp_u11, 0)} 美元（{rating(U(tp_u11))}）；出貨量改用資料中心層較低的讀數（FY2028 起顆數少 {pct(-units_dn)}）是 {fmt(tp_alt, 0)} 美元，占比快速下降是 {fmt(shr['快速下降'][0], 0)} 美元（{spct(shr['快速下降'][1], 0)}），都還是中立。",
          hbar_chart(c1_items, "美元", colors=[RCOL[r] for r in c1_rates], ref=(px, f"現價 {fmt(px, 2)}"), ml=330) +
          fold(table(["讀法", "目標價（美元）", "相對現價", "照評等規則"], c1_rows), "展開各讀法的目標價與評等"),
          f"每一列都是模型把該項輸入換掉後整本重算的結果，不是本頁估的。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。顏色＝該讀法下的評等。「資料中心層讀數」＝把 Siliconomics 的產業新增 GW 基準，換成由 Wattonomics 換算過來的值（2027–2029 年約為現行基準的 {pct(N('圖1', '另一側÷現行 CY2027', 'Coord', 'D7'))}），NVIDIA 顆數等比例下調。「營收校準缺口全額延續」＝把 FY2027 上游推算與公司實績的落差，原封不動帶到 FY2028 以後。「倍數比停在現況」是本頁用模型的閉式公式算的：同業比較目標價＝同業中位數 × 現行倍數比 × 12 個月後前瞻 EPS，此時同業比較目標價等於現價。兩個「占比下降」案例只乘低 NVIDIA 的顆數、售價不變，比例是假設。最後兩列是只看現金流折現的目標價。",
          "Val!B40、B214；Coord!C30、C32；Sens!C990、E990、C996、C1018、C1076 與頁末「占比下降的試算」；現價 Val!B57。")

share27 = N("命題", "CY2027 NVIDIA 金額份額", "Units", "D32")
gm27 = N("命題", "FY2027 毛利率", "PL", "D171")
gm28B = N("命題", "FY2028 毛利率 B", "PL", "E171")
hbm_single = N("命題", "HBM 單項對 FY2028 毛利率（百分點）", "Recon", "B65")
epsB = wb.row("命題", "EPS B", "PL", 316, "CDEFGHI", ["FY2026A", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"])
epsA = wb.row("命題", "EPS A", "PL", 307, "CDEFGHI", ["FY2026A", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"])
epsC = wb.row("命題", "EPS C", "PL", 325, "CDEFGHI", ["FY2026A", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"])
EPK = max(range(1, 7), key=lambda i: epsB[i])
EPK_Y = ["FY2026", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "FY2032"][EPK]
judge(EPK == 2 and epsB[2] > epsB[3] > epsB[4], f"「每股盈餘 FY2028 見頂、之後兩年下降」：現在高點在 {EPK_Y}")
UM28B = N("圖5", "基準情境 NVIDIA 顆數係數 2028", "In", "E207")
UM29B = N("圖5", "基準情境 NVIDIA 顆數係數 2029", "In", "E208")
UM29C = N("圖5", "保守情境 NVIDIA 顆數係數 2029", "In", "E210")
for _c, _k in (("207", "unv28_B"), ("208", "unv29_B"), ("210", "unv29_C")): assert wb.raw("In", f"A{_c}") == _k, _k
assert UM29C <= UM29B + 1e-9
UA28, UA29 = N("圖5", "全產業顆數係數 2028", "In", "E" + next(c[1:] for (s, c), v in wb.cells.items() if s == "In" and v == "um28_B")), N("圖5", "全產業顆數係數 2029", "In", "E" + next(c[1:] for (s, c), v in wb.cells.items() if s == "In" and v == "um29_B"))
gwb = [N("命題", f"產業部署 GW {y}", "Coord", f"B{r}") for y, r in ((2026, 6), (2027, 7), (2028, 8), (2029, 9))]
u28B, u29B, u30B = (N("命題", f"認列顆數 {y}", "PL", f"{c}135") for y, c in (("FY2028", "E"), ("FY2029", "F"), ("FY2030", "G")))
flat_g = N("命題", "顆數持平案 FY2030 EPS 年增", "Sens", "N18")
thesis_pe = N("命題", "命題原值：現價 ÷ 2027 年 EPS", "Val", "B61")
props = table(["命題（模型建立時設定）", "模型現在的答案", "判讀"], num_from=9, rows=[
    ["ASIC 會把 NVIDIA 的加速器金額份額壓到 2027 年約 75%～80%", f"日曆年 2027 年 {pct(share27, 1)}（三情境相同）", f"低於命題下緣 75%（差 {fmt((0.75 - share27) * 100, 1)} 個百分點）"],
    ["HBM 漲價把毛利率壓低約 2～3 個百分點（FY2028 對 FY2027）", f"毛利率 {pct(gm27, 1)} → {pct(gm28B, 1)}（基準情境，{spct((gm28B - gm27), 1).replace('%', '')} 個百分點）；其中 HBM 單項 {spct(hbm_single / 100, 1).replace('%', '')} 個百分點", f"合計 {fmt((gm27 - gm28B) * 100, 1)} 個百分點，{'略高於' if (gm27 - gm28B) > .03 else '落在'}命題區間；HBM 單項更大，世代與產品組合（{spct(N('命題', '世代與產品組合（百分點）', 'Recon', 'B63') / 100, 1).replace('%', '')} 個百分點）抵掉一部分"],
    ["加速器顆數不再成長以後，EPS 還能不能成長", f"基準情境 EPS：FY2029 {fmt(epsB[3], 2)} → FY2030 {fmt(epsB[4], 2)} 美元（{spct(epsB[4] / epsB[3] - 1)}）；樂觀情境下把 2029 年顆數壓成與 2028 年持平時，FY2030 EPS 年增 {spct(flat_g)}", "不能：顆數持平時 EPS 幾乎不動；基準情境的顆數是下降的，EPS 跟著下降"],
    [f"現價約為 2027 年 EPS 的 {fmt(thesis_pe, 1)} 倍", f"同口徑（現價 ÷ FY2028 EPS，基準情境）＝{fmt(N('命題', '現價 ÷ FY2028 EPS B', 'Val', 'C58'), 1)} 倍。另一個口徑：現價 ÷ 12 個月後的前瞻 EPS（2028 年 1–12 月，情境加權 {fmt(eps_ntm, 2)} 美元）＝{fmt(pe_now, 1)} 倍，同業中位數 {fmt(pe_peer, 1)} 倍", "比命題設定時更便宜。注意兩邊 EPS 期間不同：NVIDIA 用 12 個月後起算的一年，同業用現在起算的一年（見資料狀態的待決定事項）"],
])
sec1 = sec("s1", "1　命題與核心問題", "模型的命題：NVIDIA 營收＝加速器顆數 × 每顆售價＋網通附掛；ASIC 競爭與 HBM 漲價壓縮份額與毛利。<b>核心問題：和同業一樣的本益比夠不夠；ASIC 搶走占比、加速器顆數不再成長以後，每股盈餘還能不能成長。</b>會計年度 FY2028＝2027 年 2 月～2028 年 1 月。") + c0 + c1 + \
    tcard("t1", "表 1", "模型建立時的四個命題，現在各自的答案是什麼？", "四題裡與「量」直接相關的是第三題：<b>顆數不成長，EPS 就不成長；模型基準情境裡，每股盈餘在 FY2028 就見頂</b>；其餘三題講份額、毛利與估值。", props,
         "金額份額＝NVIDIA 各世代顆數 × 模組售價 ÷ 全部加速器金額（ASIC 每顆金額讀 Siliconomics）。HBM 單項＝HBM 價格效果加上吸收比例效果中屬於 HBM 的份額（模型 Recon 頁 G 節整本重算）。",
         "Units!D32；PL!D171、E171、F316、G316；Recon!B65；Sens!N18；Val!B61、B204、B33、B35。")

# ───────── 2 估值 ─────────
four = [("① 現金流折現（DCF，情境加權）", tp_dcf), ("② 同業比較（與同業同本益比）", tp_cadj), ("②′ 對照：同業比較加過去十年溢價", cmp_hist), ("③ 加權目標價（評等依此）", tp), ("④ 市場共識目標價", tp_cons)]
a_dcf = reg(P, "圖2", "上檔歸因：DCF", w_dcf * (tp_dcf - px) / px, "本頁計算：In!E165 ×（Val!B214 − 現價）÷ 現價")
a_craw = reg(P, "圖2", "上檔歸因：未調整同業比較", (1 - w_dcf) * (tp_craw - px) / px, "本頁計算")

assert abs(a_dcf + a_craw - up) < 1e-9 and abs(tp_craw - tp_cadj) < 1e-9
c2 = card("c2", "圖 2", "四個目標價各是多少，離現價多遠？",
          f"加權目標價 {fmt(tp, 2)} 美元＝DCF {fmt(tp_dcf, 2)} 與同業比較 {fmt(tp_cadj, 2)} 各半。同業比較是 DCF 的 {fmt(reg(P, '圖2', '同業比較 ÷ DCF', tp_cadj / tp_dcf, '本頁計算：Val!B215 ÷ Val!B214'), 1)} 倍，兩個方法的答案相反。上檔 {spct(up)} 拆開看：DCF {spct(a_dcf)}，<b>同業比較 {spct(a_craw)}</b>。上檔全部來自同業比較。",
          hbar_chart(four, "美元", colors=[C[0], C[1], "#f9b48f", "#191919", C[6]], ref=(px, f"現價 {fmt(px, 2)}（{px_date}）"), ml=260),
          f"① 三情境 DCF 價值推到 12 個月後，以樂觀 {pct(N('圖2', '情境權重 A', 'In', 'E159'))}／基準 {pct(N('圖2', '情境權重 B', 'In', 'E160'))}／保守 {pct(N('圖2', '情境權重 C', 'In', 'E161'))} 加權（權重為 Assumed）。② 同業前瞻本益比中位數 {fmt(pe_peer, 1)} 倍 × 倍數比 {fmt(rm, 2)}（與同業相同）× 12 個月後前瞻 EPS {fmt(eps_ntm, 2)} 美元。②′ 把倍數比換成過去十年的 {fmt(rm_h, 2)}，不進目標價。③＝① × {pct(w_dcf)}＋② × {pct(1 - w_dcf)}。④ 為賣方平均（Interested-party，只對照）。",
          "Val!B214–B218、B33、B35、B198；In!E159–E161、E165。")

scn = ["樂觀（A）", "基準（B）", "保守（C）"]
dcf_rows = []
for lab, r, d in [("明確期現金流現值（十億美元）", 12, 0), ("終值現值（十億美元）", 13, 0), ("企業價值（十億美元）", 14, 0), ("每股價值，評價日（美元）", 19, 2), ("每股價值，推到 12 個月後（美元）", 20, 2), ("終值占企業價值", 21, None)]:
    vals = wb.row("表2", lab, "Val", r, "BCD", scn)
    dcf_rows.append([lab] + [pct(v) if d is None else fmt(v, d) for v in vals])
wacc = N("表2", "WACC", "Val", "B9"); ke = N("表2", "股權成本", "Val", "B6"); g = N("表2", "永續成長率", "Val", "B10")
beta = N("表2", "β", "In", "E170"); rf = N("表2", "無風險利率", "In", "E169"); erp = N("表2", "股權風險溢酬", "In", "E171")
netc = N("表2", "淨現金（滾到評價日，十億美元）", "Val", "B17"); shv = N("表2", "評價用稀釋股數（十億股）", "Val", "B18")
t2 = tcard("t2", "表 2", f"現金流折現法怎麼算出 {fmt(tp_dcf, 0)} 美元？",
          f"折現率（WACC）<b>{pct(wacc, 1)}</b>：股權成本 {pct(ke, 1)}＝無風險利率 {pct(rf, 1)}＋β {fmt(beta, 2)} × 風險溢酬 {pct(erp, 1)}。三情境推到 12 個月後為 {fmt(N('表2', 'DCF 保守', 'Val', 'D20'), 0)}～{fmt(N('表2', 'DCF 樂觀', 'Val', 'B20'), 0)} 美元，{n_dcf_up} 個情境高於現價。",
          table(["項目"] + scn, dcf_rows),
          f"自由現金流＝稅後營業利益＋折舊 − 資本支出 − 營運資金增加，明確期 FY2027–FY2032；終值用永續成長率 {pct(g, 1)}、新投資報酬率等於折現率。企業價值加淨現金 {fmt(netc, 1)} 十億美元，除以 {fmt(shv, 2)} 十億股。β 為自算產業 β 重新加槓桿。折現期間（評價日到目標時點）{fmt(N('表2', '折現期間（年）', 'Val', 'B202'), 2)} 年；持有期間（現價日到目標時點）{fmt(N('表2', '持有期間（年）', 'Val', 'B203'), 0)} 年，上檔空間是這段期間的價格變化，不是年化報酬。",
          "Val!B6–B23、B12:D21；In!E169–E171。")

peers = []
for r in range(27, 32):
    peers.append([esc(S("表3", f"同業 {r}", "Val", f"A{r}")), fmt(N("表3", f"同業前瞻本益比 {r}", "Val", f"C{r}"), 1), esc(S("表3", f"價格日 {r}", "Val", f"D{r}")), tag("Interested-party")])
peers.append(["<b>中位數</b>", f"<b>{fmt(pe_peer, 1)}</b>", "", ""])
peers.append(["NVIDIA 現價隱含", f"{fmt(pe_now, 1)}", px_date, tag("Derived")])
t3 = tcard("t3", "表 3", "同業比較法用了哪些同業、倍數多少？",
          f"同業前瞻本益比中位數 {fmt(pe_peer, 1)} 倍；NVIDIA 現價只有 {fmt(pe_now, 1)} 倍，是同業的 <b>{fmt(rm_now, 2)} 倍</b>（NVIDIA 這邊用模型自己 12 個月後起算的 EPS）。模型假設它回到和同業一樣（1 倍），不假設回到過去十年的 {fmt(rm_h, 2)} 倍。市場共識口徑的最近一年讀數見圖 8。",
          table(["公司", "前瞻 12 個月本益比（倍）", "價格日", "標記"], peers, num_from=1),
          "同業本益比＝價格日收盤 ÷ 資料商彙整的未來 12 個月共識 EPS（各家共識日期為 2026 年 11 月中到 12 月下旬，都在最近一次財報之後；價格已換到表列日期）。NVIDIA 現價隱含倍數的分母是本模型情境加權的「12 個月後前瞻 EPS」（2028 年 1–12 月）。目標價是 12 個月後的價格，所以用現在的前瞻倍數，乘 12 個月後的前瞻盈餘；前提是同業倍數一年後不變。",
          "Val!A27:D31、B33、B204、B205、B198。")
sec2 = sec("s2", "2　估值") + c2 + t2 + t3

# ───────── 3 敏感度 ─────────
biz, par = [], []
for r in range(1027, 1069):
    nm = wb.raw("Sens", f"A{r}")
    if not isinstance(nm, str):
        continue
    a, b = wb.raw("Sens", f"B{r}"), wb.raw("Sens", f"C{r}")
    a = reg(P, "圖3-4", f"{nm} 低案", a, f"Sens!B{r}") if isinstance(a, float) else None
    b = reg(P, "圖3-4", f"{nm} 高案", b, f"Sens!C{r}") if isinstance(b, float) else None
    (biz if r <= 1058 else par).append((nm, a, b))
mag = lambda t: max(abs(x) for x in t[1:] if x is not None)
biz_top = sorted(biz, key=mag, reverse=True)[:8]
par_s = sorted(par, key=mag, reverse=True)
n_small = sum(1 for t in biz if mag(t) < 0.02)
c3 = card("c3", "圖 3", "哪些業務假設最能撼動目標價？",
          f"最大的是<b>同業比較用幾倍</b>：回到過去十年的 {fmt(rm_h, 2)} 倍是 {spct(tp_hist / tp - 1)}，用最近一年的 {fmt(r_last, 2)} 倍是 {spct(tp_ly / tp - 1)}。其次是 Rubin 售價、營收校準係數與出貨顆數：Rubin 售價低／高時 {spct(wb.raw('Sens', 'B1035'))}／{spct(wb.raw('Sens', 'C1035'))}，顆數 ±10% 時 {spct(wb.raw('Sens', 'B1033'))}／{spct(wb.raw('Sens', 'C1033'))}。{len(biz)} 項業務假設裡有 {n_small} 項影響不到 2%。",
          tornado(biz_top),
          "每一項都是把該輸入換成低值或高值後整本重算的加權目標價，除以基準。只列影響最大的 8 項；「低案／高案」指輸入的低值與高值，不是目標價的高低（例如 Blackwell 售價低案反而使目標價上升，因為營收校準會把缺口移到後面世代）。執行長異動各案的設定值都是 Assumed，沒有實證，只作敏感度。",
          "Sens!A1027:C1058（模型敏感度頁「加權目標價相對基準」表）。")
c4 = card("c4", "圖 4", "折現率、權重這些估值參數影響多大？",
          f"<b>兩個方法的權重</b>影響最大：DCF 權重 30% 時目標價 {spct(par_s[0][1])}、70% 時 {spct(par_s[0][2])}。折現率加減 1 個百分點只動約 2%，因為 DCF 只占加權目標價金額的 {pct(N('圖4', 'DCF 金額占比', 'Val', 'B206'))}。",
          tornado(par_s),
          "一次只動一個參數，同業比較法不變（權重案例除外）。",
          "Sens!A1059:C1068。")
eps_rows = []
for r in [5, 6, 9, 10, 11, 12, 16, 17, 18, 20, 21]:
    eps_rows.append([esc(S("表4", f"案例 {r}", "Sens", f"A{r}")), fmt(N("表4", f"FY2028 EPS {r}", "Sens", f"D{r}"), 2), spct(N("表4", f"FY2028 相對基準 {r}", "Sens", f"E{r}")), fmt(N("表4", f"FY2029 EPS {r}", "Sens", f"I{r}"), 2), spct(N("表4", f"FY2029 相對基準 {r}", "Sens", f"J{r}"))])
t4 = tcard("t4", "表 4", "各項假設變動時，EPS 變多少？",
          f"以樂觀情境為底（FY2028 EPS {fmt(N('表4', '基準 FY2028 EPS', 'Sens', 'D4'), 2)}、FY2029 {fmt(N('表4', '基準 FY2029 EPS', 'Sens', 'I4'), 2)} 美元）。<b>量的影響在 FY2029 才拉開</b>：換成基準情境的顆數，FY2028 EPS 只少 {pct(-N('表4', '情境 B FY2028', 'Sens', 'E20'))}，FY2029 少 {pct(-N('表4', '情境 B FY2029', 'Sens', 'J20'))}。",
          table(["案例（一次動一項）", "FY2028 EPS（美元）", "相對樂觀情境", "FY2029 EPS（美元）", "相對樂觀情境"], eps_rows),
          "模型敏感度頁主表，活頁簿公式即時計算。EPS 口徑＝GAAP 扣除權益證券損益。",
          "Sens!A4:J21。")
sec3 = sec("s3", "3　敏感度") + c3 + c4 + t4

# ───────── 4 反向 DCF ─────────
rv = [
    ["支持現價需要的企業價值（十億美元）", fmt(N("表5", "所需 EV", "RevDCF", "B10"), 0), fmt(N("表5", "模型 EV（基準情境）", "RevDCF", "B11"), 0), f"要放大 {fmt(N('表5', 'EV 倍數', 'RevDCF', 'B12'), 2)} 倍"],
    ["FY2028–FY2032 營業利益率（其他不變）", pct(N("表5", "隱含營業利益率", "RevDCF", "B32"), 1), pct(N("表5", "模型等效營業利益率", "RevDCF", "B31"), 1), esc(S("表5", "判讀", "RevDCF", "B33"))],
    ["FY2028 營收（十億美元；之後各年同比例放大）", fmt(N("表5", "隱含 FY2028 營收", "RevDCF", "B40"), 0), fmt(N("表5", "模型 FY2028 營收", "RevDCF", "B41"), 0), f"年增 {pct(N('表5', '隱含 FY2028 年增', 'RevDCF', 'B42'), 1)}，模型 {pct(N('表5', '模型 FY2028 年增', 'RevDCF', 'B43'), 1)}"],
    ["折現率（現金流不變）", pct(N("表5", "隱含 WACC", "RevDCF", "B87"), 1), pct(N("表5", "模型 WACC", "RevDCF", "B88"), 1), "降 " + fmt((wacc - wb.raw("RevDCF", "B87")) * 100, 1) + " 個百分點"],
    ["只看同業比較：前瞻本益比（倍）", fmt(N("表5", "隱含本益比", "RevDCF", "B95"), 1), fmt(N("表5", "模型採用本益比", "RevDCF", "C95"), 1), f"現價只需模型倍數的 {pct(1 + N('表5', '本益比差距', 'RevDCF', 'D95'))}"],
    ["評等升為買進需要的倍數比（NVIDIA ÷ 同業）", fmt(k_up, 2), fmt(rm, 2), f"現在是 {fmt(rm_now, 2)}（用模型自己的 EPS）"],
]
sec4 = sec("s4", "4　反向 DCF：現價隱含什麼") + tcard("t5", "表 5", "要讓現價合理，哪些數字必須成立？",
    f"只看基準情境的現金流，現價<b>偏高很多</b>：要支持現價，營收得比模型高 {pct(N('表5', '營收倍數', 'RevDCF', 'B39') - 1)}，或折現率由 {pct(wacc, 1)} 降到 {pct(wb.raw('RevDCF', 'B87'), 1)}；三個情境加權後是 {fmt(tp_dcf, 0)} 美元，也低於現價。從同業比較看，現價<b>便宜很多</b>：只需 {fmt(wb.raw('RevDCF', 'B95'), 1)} 倍本益比。兩個方法方向相反，目標價是兩者的平均。",
    table(["一次只動一項", "現價隱含", "模型", "差距"], rv),
    "DCF 各列以基準情境（B）的現金流反解「推到 12 個月後的每股價值＝現價」。最後一列：其他不變時，倍數比到該值，上檔空間剛好到 +25%。",
    "RevDCF!B10:B12、B31:B43、B87:B88、B95:D95；Recon!B48。")

# ───────── 5 損益 ─────────
ys = ["FY2024A", "FY2025A", "FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
cols = "CDEFGHIJ"
IS = {}
for lab, r in [("營收", 343), ("營收年增率", 344), ("營業成本", 345), ("毛利", 346), ("毛利率", 347), ("營業費用", 348), ("營業利益", 349), ("營業利益率", 350), ("其他收入", 351), ("稅前利益", 352), ("所得稅", 353), ("稅後淨利", 354), ("淨利率", 355), ("稀釋股數", 356), ("EPS", 357)]:
    IS[lab] = wb.row("表6", lab, "PL", r, cols, ys)
is_rows = []
for lab, unit, kind in [("營收", "十億美元", 1), ("營收年增率", "%", 0), ("營業成本", "十億美元", 1), ("毛利", "十億美元", 1), ("毛利率", "%", 0), ("營業費用", "十億美元", 1), ("營業利益", "十億美元", 1), ("營業利益率", "%", 0), ("其他收入", "十億美元", 1), ("稅前利益", "十億美元", 1), ("所得稅", "十億美元", 1), ("稅後淨利", "十億美元", 1), ("淨利率", "%", 0), ("稀釋股數", "十億股", 2), ("EPS", "美元", 2)]:
    is_rows.append([f"{lab}（{unit}）"] + [pct(v, 1) if kind == 0 else fmt(v, 1 if kind == 1 else 2) for v in IS[lab]])
revA = wb.row("圖5", "營收 A", "PL", 302, "CDEFGHI"); revB = wb.row("圖5", "營收 B", "PL", 311, "CDEFGHI"); revC = wb.row("圖5", "營收 C", "PL", 320, "CDEFGHI")
ys2 = ["FY2026A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "FY2032E"]
c5 = card("c5", "圖 5", "三個情境的營收差在哪一年拉開？",
          f"FY2028 三情境只差 {pct(revA[2] / revC[2] - 1)}；<b>FY2029 樂觀 {fmt(revA[3], 0)}、基準 {fmt(revB[3], 0)}、保守 {fmt(revC[3], 0)} 十億美元</b>，樂觀比基準高 {pct(revA[3] / revB[3] - 1)}。保守情境 FY2030 是 {fmt(revC[4], 0)}、基準 {fmt(revB[4], 0)}。基準與保守情境的營收都在 FY2028 見頂。樂觀與基準的差別主要來自 2028 年以後的出貨顆數（各情境的記憶體價格路徑也不同）。",
          line_chart(ys2, [{"name": "樂觀（A）", "y": revA, "color": C[2]}, {"name": "基準（B）", "y": revB, "color": C[0], "label_pts": [0, 1, 2, 3, 4]}, {"name": "保守（C）", "y": revC, "color": C[1]}], "十億美元", split=1),
          f"FY2027E＝第一至三季實績加第四季公司指引中點。FY2028–FY2030 由顆數 × 售價推導；FY2031 起上游市場層沒有資料，改用收斂法（營收年增線性收斂到長期值）。基準情境的產業部署電力讀 Siliconomics，再假設 NVIDIA 占電力的比重維持 2027 年水準，換成顆數係數 2028 年 ×{fmt(UM28B, 2)}、2029 年 ×{fmt(UM29B, 2)}（低於全產業平均的 {fmt(UA28, 2)}、{fmt(UA29, 2)}，因為 Broadcom、Marvell 兩頁假設自研晶片也維持 2027 年比重，總量不變時兩邊要用同一個假設）。",
          "PL!C302:I302、C311:I311、C320:I320。")
c6 = card("c6", "圖 6", "EPS 會走到哪裡？",
          f"基準情境 EPS 從 FY2027 的 {fmt(epsB[1], 2)} 美元升到 FY2028 的 {fmt(epsB[2], 2)} 美元，<b>之後就往下</b>：FY2029 {fmt(epsB[3], 2)}（{spct(epsB[3] / epsB[2] - 1)}）、FY2030 {fmt(epsB[4], 2)}、FY2032 {fmt(epsB[6], 2)}。這是「量」造成的：全產業每年新增電力 2027 年 {fmt(gwb[1], 1)} GW、2028 年 {fmt(gwb[2], 1)}、2029 年 {fmt(gwb[3], 1)}，幾乎不增加；新一代晶片每顆用電更多，同樣的電力裝得下的顆數變少，NVIDIA 認列顆數由 FY2028 的 {fmt(u28B, 1)} 百萬顆降到 FY2029 的 {fmt(u29B, 1)}。FY2031 以後再加上模型把淨利率往十年平均收斂的設定。樂觀情境沒有見頂，FY2032 為 {fmt(epsA[6], 2)} 美元；保守情境 FY2030 是 {fmt(epsC[4], 2)}。",
          line_chart(ys2, [{"name": "樂觀（A）", "y": epsA, "color": C[2]}, {"name": "基準（B）", "y": epsB, "color": C[0], "label_pts": [0, 1, 2, 3, 4, 5, 6]}, {"name": "保守（C）", "y": epsC, "color": C[1]}], "美元／股", split=1),
          "EPS 口徑＝GAAP 扣除權益證券損益（含股票薪酬），近似公司新的 non-GAAP。延伸期（FY2031–FY2032）淨利率：樂觀維持最後一年、基準收斂到最後一年與十年平均的中點、保守收斂到十年平均。",
          "PL!C307:I307、C316:I316、C325:I325。")
t6 = tcard("t6", "表 6", "標準損益表（基準情境；3 年實績＋5 年預估）",
          f"口徑：Non-GAAP（GAAP 扣除權益證券損益）。營收 FY2026 {fmt(IS['營收'][2], 0)} → FY2028 {fmt(IS['營收'][4], 0)} → FY2030 {fmt(IS['營收'][6], 0)} 十億美元；毛利率 FY2028 {pct(IS['毛利率'][4], 1)}、FY2029 {pct(IS['毛利率'][5], 1)}、FY2030 {pct(IS['毛利率'][6], 1)}。",
          table(["項目"] + ys, is_rows),
          "FY2028E–FY2031E 所依賴的產業新增 GW 仍在對帳中（見第 8 章）。FY2031E 的營業費用是毛利減營業利益的殘差（營業利益由延伸期淨利反推），不是費用假設，所以該年費用率跳升。FY2024–FY2026 為 10-K 實績。",
          "PL!C343:J357（模型「標準損益表」區塊）。")
sec5 = sec("s5", "5　損益") + c5 + c6 + t6

# ───────── 6 驅動因子 ─────────
fy = ["FY2027", "FY2028", "FY2029", "FY2030"]
segB = {nm: wb.row("圖7", nm, "PL", r, "DEFG", fy) for nm, r in [("Blackwell", 148), ("Rubin", 149), ("Rubin Ultra", 150), ("Hopper", 151), ("網通", 157), ("Edge Computing", 159)]}
totB = wb.row("圖7", "營收合計 B", "PL", 161, "DEFG", fy)
c7 = card("c7", "圖 7", "營收是怎麼由各世代晶片堆出來的？（基準情境）",
          f"FY2028 營收 {fmt(totB[1], 0)} 十億美元裡，<b>Rubin 一個世代就占 {pct(segB['Rubin'][1] / totB[1])}</b>；Blackwell 從 FY2027 的 {fmt(segB['Blackwell'][0], 0)} 掉到 {fmt(segB['Blackwell'][1], 0)}。FY2029 營收降到 {fmt(totB[2], 0)}：Rubin 掉到 {fmt(segB['Rubin'][2], 0)}，Rubin Ultra 由 {fmt(segB['Rubin Ultra'][1], 0)} 升到 {fmt(segB['Rubin Ultra'][2], 0)}，補不回來；FY2030 再降到 {fmt(totB[3], 0)}。",
          bar_chart(fy, [{"name": k, "y": v} for k, v in segB.items()], "十億美元", stacked=True),
          "分部推導：資料中心運算營收＝各世代認列顆數 × 每顆售價（GPU 模組、CPU、LPDDR 與機櫃加價中 NVIDIA 保留的部分）；網通＝網通市場模型中歸屬 NVIDIA 的金額，隨顆數同比例縮放；Edge Computing（遊戲、PC、工作站、車用）＝FY2027 錨點 × 固定年增率。",
          "PL!D148:G151、D157:G157、D159:G159、D161:G161。")
krec = N("表7", "認列顆數乘數", "PL", "D130")
kf28 = N("表7", "校準係數 FY2028", "PL", "E130"); kf29 = N("表7", "校準係數 FY2029", "PL", "F130")
drv = []
for nm, ru, rp in [("Blackwell", 131, 136), ("Rubin", 132, 137), ("Rubin Ultra", 133, 138), ("Hopper", 134, 139)]:
    u = wb.row("表7", f"{nm} 認列顆數", "PL", ru, "DEFG", fy); p = wb.row("表7", f"{nm} 每顆售價", "PL", rp, "DEFG", fy)
    drv.append([f"{nm} 認列顆數（百萬顆）"] + [fmt(x, 2) for x in u])
    drv.append([f"{nm} 每顆售價（千美元）"] + [fmt(x, 1) for x in p])
utot = wb.row("表7", "認列顆數合計 B", "PL", 135, "DEFG", fy)
drv.append(["<b>認列顆數合計（百萬顆）</b>"] + [f"<b>{fmt(x, 2)}</b>" for x in utot])
drv.append(["毛利率"] + [pct(x, 1) for x in wb.row("表7", "毛利率 B", "PL", 171, "DEFG", fy)])
drv.append(["HBM 成本占營收"] + [pct(x, 1) for x in wb.row("表7", "HBM 占營收 B", "PL", 164, "DEFG", fy)])
t7 = tcard("t7", "表 7", "顆數與售價各是多少？（基準情境）",
          f"認列顆數 FY2027 {fmt(utot[0], 2)} 百萬顆 → FY2028 <b>{fmt(utot[1], 2)}</b>（{spct(utot[1] / utot[0] - 1)}）→ FY2030 {fmt(utot[3], 2)}。FY2028 顆數少了、營收還增加，是因為主力從每顆約 {fmt(wb.raw('PL', 'D136'), 0)} 千美元的 Blackwell 換成約 {fmt(wb.raw('PL', 'E137'), 0)} 千美元的 Rubin。",
          table(["項目"] + fy, drv),
          f"認列顆數＝市場層顆數 × 情境係數 × 校準係數（FY2027 為 {fmt(krec, 3)}、FY2028 為 {fmt(kf28, 2)}、FY2029 起樂觀情境 {fmt(N("表7", "樂觀情境校準係數 FY2029 起", "In", "E202"), 2)}、基準與保守 {fmt(wb.raw("In", "E203"), 2)}）。校準係數的意思：照市場層顆數與售價由下而上算出的 FY2027 資料中心營收是 {fmt(N('表7', '未校準由下而上', 'Recon', 'C14'), 0)} 十億美元，公司實績加指引只有 {fmt(N('表7', '公司錨點', 'Recon', 'B14'), 0)}，模型把 FY2027 的顆數等比例縮到對上；FY2028 起不再全額沿用，因為上游 2027 年顆數與售價已改成 NVIDIA 認列口徑，再打同樣的折扣會重複。所以表中是「營收校準後的等值顆數」，不是實體出貨顆數。",
          "PL!D130:G139、D164:G164、D171:G171；Recon!B14、C14。")
tags = [
    ["各世代出貨顆數（市場層）", "FY2028 起每 ±10%", spct(N("表8", "顆數 低", "Sens", "D996")) + "／" + spct(N("表8", "顆數 高", "Sens", "F996")), tag("Interested-party"), "賣方與研調估計，經 Siliconomics 讀入（2027 年為 Siliconomics 自建估計，561 萬封裝，區間 428–664 萬）；看季度資料中心營收、台積電 CoWoS 分配"],
    ["營收校準係數（FY2028 起 1.0；樂觀情境 FY2029 起 0.9）", "0.805～1.10", spct(N("表8", "校準缺口延續", "Sens", "D1018")) + "／" + spct(N("表8", "校準高值", "Sens", "F1018")), tag("Assumed"), "FY2027 上游推算比公司實績高兩成多；FY2028 用採購承諾與公司成長說法交叉檢查，FY2029 以後沒有公司數據；看 Rubin 出貨與認列節奏"],
    ["Rubin 模組售價", f"{fmt(N('表8', 'Rubin 售價低', 'In', 'D61'), 0)}～{fmt(N('表8', 'Rubin 售價高', 'In', 'F61'), 0)} 千美元（基準 {fmt(N('表8', 'Rubin 售價', 'In', 'E61'), 0)}）", spct(N("表8", "Rubin 低", "Sens", "D998")) + "／" + spct(N("表8", "Rubin 高", "Sens", "F998")), tag(S("表8", "Rubin 售價標記", "In", "G61")), "GPU 模組本身的售價（表 7 的每顆售價另含 CPU、LPDDR 等）；由每封裝營收倒推；看 OEM、ODM 的機架報價"],
    ["Rubin Ultra 模組售價", f"{fmt(N('表8', 'RU 售價低', 'In', 'D62'), 0)}～{fmt(N('表8', 'RU 售價高', 'In', 'F62'), 0)} 千美元（基準 {fmt(N('表8', 'RU 售價', 'In', 'E62'), 0)}）", spct(N("表8", "RU 低", "Sens", "D999")) + "／" + spct(N("表8", "RU 高", "Sens", "F999")), tag(S("表8", "RU 售價標記", "In", "G62")), "尚未發布，沿用對 Rubin 的結構比"],
    ["HBM、LPDDR 漲價由 NVIDIA 吸收的比例", "0～1（基準 0.5）", spct(N("表8", "吸收 0", "Sens", "D1002")) + "／" + spct(N("表8", "吸收 1", "Sens", "F1002")), tag(S("表8", "吸收比例標記", "In", "G81")), "取兩端中點；看 FY2028 毛利率是否達公司指引 72%～73%"],
    ["同業比較的倍數比（NVIDIA ÷ 同業本益比）", f"{fmt(r_last, 2)}（最近一年）～{fmt(rm_h, 2)}（過去十年），基準 1", spct(N("表8", "最近一年", "Sens", "D990")) + "／" + spct(N("表8", "過去十年", "Sens", "F990")), tag("Assumed"), "設成與同業相同；看每月底 NVIDIA 對同業的倍數比"],
]
t8 = tcard("t8", "表 8", "主要驅動因子的來源等級與影響", "六個主要假設裡，只有顆數有外部估計可參照（2027 年除外）；校準係數、售價、吸收比例、倍數比都是推得或假設。<b>影響最大的是倍數比：和同業一樣是判斷，不是事實。</b>",
          table(["驅動因子", "區間", "對加權目標價（低／高）", "標記", "來源與可觀察指標"], tags, num_from=9),
          "標記：Verified 可公開查證；Interested-party 來源有利害關係；Analogy 類比；Assumed 無實證；Derived 由其他數字換算。影響為整本重算。",
          "Sens!D990:F1018；In!D61:G62、G81。")
sec6 = sec("s6", "6　驅動因子", "營收＝顆數 × 售價＋網通＋Edge；以下只列基準情境。") + c7 + t7 + t8

# ───────── 7 個股模組 ─────────
yrs = [str(y) for y in range(2017, 2027)]
hc = "DEFGHIJKLM"
nv_pe = wb.row("圖8", "NVIDIA 前瞻本益比", "Val", 185, hc, yrs)
peer_med = []
for i, c in enumerate(hc):
    vals = [wb.n("圖8", f"同業 {r} {yrs[i]}", "Val", f"{c}{r}") for r in range(186, 191)]
    peer_med.append(reg(P, "圖8", f"同業中位數 {yrs[i]}", statistics.median(vals), f"本頁計算：Val!{c}186:{c}190 的中位數"))
ratio = [reg(P, "圖8", f"NVIDIA÷同業 {yrs[i]}", nv_pe[i] / peer_med[i], "本頁計算") for i in range(10)]
n_above = sum(1 for x in ratio if x > 1)
n_below = 0
for x in reversed(ratio):
    if x < rm_h:
        n_below += 1
    else:
        break
CN = '零一二三四五六七八九十'
c8 = card("c8", "圖 8｜模組一：歷史溢價", "NVIDIA 的本益比過去十年相對同業是多少？現在呢？",
          f"十年裡有 {n_above} 年 NVIDIA 比同業貴；最近一年（2025 年 11 月～2026 年 10 月）的中位數是 {fmt(nv_pe[9], 1)} 倍對同業 {fmt(peer_med[9], 1)} 倍，<b>已降到同業的 {fmt(ratio[9], 2)} 倍</b>（兩邊都用 Bloomberg 共識 EPS）；用模型自己的 EPS 算，現價是同業的 {fmt(rm_now, 2)} 倍（口徑不同，不能直接相減）。過去十年中位數之比是 {fmt(rm_h, 2)} 倍，最近 {n_below} 年的逐年比值都低於它，所以模型只用 1 倍（與同業相同）。",
          line_chart(yrs, [{"name": "NVIDIA", "y": nv_pe, "color": C[0], "label_pts": [0, 4, 9]}, {"name": "五家同業中位數", "y": peer_med, "color": C[1], "label_pts": [0, 4, 9]}], "倍（前瞻 12 個月本益比）"),
          f"每年的值＝該年度窗口（前一年 11 月～當年 10 月）各月底前瞻本益比的中位數（Bloomberg）。同業五家：AMD、Broadcom、Marvell、台積電 ADR、Qualcomm。過去十年的比值 {fmt(rm_h, 2)}＝NVIDIA 十年中位數 33.8 倍 ÷ 五家各自十年中位數的中位數 19.2 倍；圖上的逐年比值是本頁另外算的，兩者算法不同。",
          "Val!D185:M190、D198、B205。")
sc_tot = N("表9", "供應承諾合計", "Hist", "C80"); sc28 = N("表9", "FY2028 到期", "Hist", "C82")
pth = ["樂觀（A）", "基準（B）", "保守（C）", "資料中心層讀數（B）", "公司說法"]
sc_rows = []
for lab, r, d in [("FY2028 營收（十億美元）", 89, 0), ("FY2028 銷貨成本（十億美元）", 90, 0), ("FY2028 到期承諾 ÷ 銷貨成本（倍）", 91, 2), ("超出正常水位的存貨，承諾全額執行（十億美元）", 95, 0), ("要回到正常水位需取消或改期的承諾比例", 97, None)]:
    v = wb.row("表9", lab, "Recon", r, "BCDEF", pth)
    sc_rows.append([lab] + [pct(x) if d is None else fmt(x, d) for x in v])
t9 = tcard("t9", "表 9｜模組二：供應承諾", "NVIDIA 已經簽下的採購承諾，對得上各情境的出貨量嗎？",
          f"這可以用來檢查「量」。NVIDIA 截至 2026-10-25 的供應與產能承諾 {fmt(sc_tot, 0)} 十億美元，其中 FY2028 到期 {fmt(sc28, 0)}。基準情境下這是 FY2028 銷貨成本的 <b>{fmt(wb.raw('Recon', 'C91'), 2)} 倍</b>；換成資料中心層讀數是 {fmt(wb.raw('Recon', 'E91'), 2)} 倍，會多出 {fmt(wb.raw('Recon', 'E95'), 0)} 十億美元存貨。照公司自己的成長說法（約 {pct(N('表9', '公司 FY2028 成長展望', 'Hist', 'C107'))}）算，則幾乎剛好用完。模型的量明顯低於公司已備的料：要嘛模型的出貨量估得太低，要嘛公司備貨太多，現在還分不出來。",
          table(["項目"] + pth, sc_rows),
          "採購恆等式：採購等值＝銷貨成本＋存貨增加。正常存貨水位取第三季季底存貨 ÷ 年化銷貨成本。最後一列的分母是 FY2027 剩餘加 FY2028 到期的承諾（69＋203 十億美元）。承諾有一部分可取消或改期，所以這不是損失預測，而是「公司備的料對應多大的量」。模型只作對照，不進目標價。下一個檢驗點：FY2027 第四季財報的年底存貨（承諾全額執行約 "
          f"{fmt(N('表9', '年底存貨 全額', 'Recon', 'B84'), 0)}、照趨勢約 {fmt(N('表9', '年底存貨 趨勢', 'Recon', 'B85'), 0)} 十億美元）。承諾金額出自 NVIDIA 8-K（2026-11-17，Verified）；公司成長說法取自第三季法說逐字稿（Interested-party）。",
          "Hist!C80、C82、C107；Recon!B84:B85、B89:F97。")
ceo = []
for r, lo, hi in [(993, "10／45／45", "20／55／25"), (995, "加 0.5 個百分點", "加 2 個百分點")]:
    nm = S("表10", f"案例 {r}", "Sens", f"A{r}").split("：")[-1].split(" ")[0]
    a, b = N("表10", f"{r} 低", "Sens", f"C{r}"), N("表10", f"{r} 高", "Sens", f"E{r}")
    if a > b:   # 目標價較低的一端放「較保守」
        a, b, lo, hi = b, a, hi, lo
    ceo.append([esc(nm), f"{lo}：{fmt(a, 0)}（{rating(U(a))}）", f"{hi}：{fmt(b, 0)}（{rating(U(b))}）", tag("Assumed")])
t3c = wb.raw("Sens", "C1076")
ceo_all = [wb.raw('Sens', f'{c}{r}') for r in (993, 995) for c in 'CE'] + [t3c]
ceo.append(["兩項同時成立（折現率加 1 個百分點、權重 15／55／30）", f"{fmt(t3c, 0)}（{rating(U(t3c))}）", "—", tag("Assumed")])
t10 = tcard("t10", "表 10｜模組三：執行長異動", "執行長異動如果提高風險，目標價掉到哪？",
           f"兩組保守假設各自或同時成立，加權目標價落在 {fmt(min(ceo_all), 0)}～{fmt(max(ceo_all), 0)} 美元，<b>" + (f"評等都還是{rating(U(min(ceo_all)))}" if rating(U(min(ceo_all))) == rating(U(max(ceo_all))) == rate else f"評等落在{rating(U(min(ceo_all)))}～{rating(U(max(ceo_all)))}") + "</b>。這些設定值沒有跨公司實證，模型只放在敏感度，基準不採。",
           table(["假設", "較保守的一端（美元）", "較溫和的一端（美元）", "標記"], ceo, num_from=9),
           "「情境權重」＝樂觀／基準／保守的權重（基準為 30／50／20）；「治理風險溢酬」＝折現率單向加點。事件本身的一手來源模型沒有收錄。",
           "Sens!A993:E995、C1076。")
sec7 = sec("s7", "7　NVIDIA 專屬模組") + c8 + t9 + t10

# ───────── 8 對帳 ─────────
cy = ["2026", "2027", "2028", "2029"]
gw_base = wb.row("圖9", "現行基準 GW", "Coord", None, [], []) if False else [N("圖9", f"現行基準 GW {y}", "Coord", f"B{6 + i}") for i, y in enumerate(cy)]
gw_alt = [N("圖9", f"另一側讀數 GW {y}", "Coord", f"C{6 + i}") for i, y in enumerate(cy)]
gw_sup = [N("圖9", f"供給側讀數 GW {y}", "Coord", f"I{6 + i}") for i, y in enumerate(cy)]
st_conv = [reg(P, "圖9", f"層級現行檔換算值 {y}", ST["years"][y]["converted"], f"siliconomics/data/baseline_status.json years.{y}.converted") for y in cy]
st_base = [reg(P, "圖9", f"層級現行檔基準 {y}", ST["years"][y]["sil_base"], f"siliconomics/data/baseline_status.json years.{y}.sil_base") for y in cy]
same = all(abs(a - b) < 0.01 for a, b in zip(gw_alt, st_conv)) and all(abs(a - b) < 0.01 for a, b in zip(gw_base, st_base))
flags = [N("圖9", f"對帳中旗標 {y}", "Coord", f"E{6 + i}") for i, y in enumerate(cy)]
judge(flags == [1, 1, 1, 1], f"圖 9「2026–2029 四年都標為對帳中」：模型旗標現在是 {flags}")
def _raw27():
    """晶片側原始推算（上游決策頁寫明改當高情境、沒有採用）；讀不到就不寫。"""
    try:
        w = WB(P, f"siliconomics/model/*_Siliconomics_{SILV.split()[-1]}.xlsx")
    except (AssertionError, OSError, subprocess.CalledProcessError):
        return ""
    for (sh, ce), v in w.cells.items():
        k = re.search(r"原供給側讀數 ([\d.]+) GW", v) if sh == "Decisions" and isinstance(v, str) else None
        if k:
            v_ = reg(P, "圖9", "2027 年晶片側原始推算 GW", float(k[1]), f"{SILV} 活頁簿 Decisions!{ce}")
            return f"2027 年晶片側原始推算是 {fmt(v_, 1)} GW，{'比基準高' if v_ > gw_base[1] else '比基準低'}，模型沒有採用。"
    return ""


eqy = [y for y, a, b in zip(cy, gw_sup, gw_base) if abs(a - b) < 0.01]
SUPN = "樂觀情境用的量" + (f"（{eqy[0]}{'–' + eqy[-1][2:] if len(eqy) > 1 else ''} 年同基準）" if eqy else "")
judge(gw_alt[2] < gw_base[2] < gw_sup[2], f"圖 9「基準是中間那條」：2028 年 {gw_alt[2]:.1f}／{gw_base[2]:.1f}／{gw_sup[2]:.1f}")
c9 = card("c9", "圖 9", "模型讀的「量」是哪一個？三種讀數差多少？",
          f"每年新增的資料中心 GW 有三種讀數。模型的基準情境用中間那條（Siliconomics 基準，2028 年 {fmt(gw_base[2], 1)} GW）；樂觀情境用的量最高，{fmt(gw_sup[2], 1)} GW，按晶片出貨推得；<b>由資料中心層（Wattonomics）換算的最低，只有 {fmt(gw_alt[2], 1)} GW</b>。兩層的讀數還沒有對上，所以 2026–2029 四年都標為「對帳中」。圖例由上到下：{SUPN}、Siliconomics 基準（模型採用）、Wattonomics 換算。",
          line_chart(cy, [{"name": SUPN, "y": gw_sup, "color": C[2], "label_pts": [2, 3]}, {"name": "Siliconomics 基準", "y": gw_base, "color": C[0], "label_pts": [0, 1, 2, 3]}, {"name": "Wattonomics 換算", "y": gw_alt, "color": C[1], "label_pts": [0, 1, 2, 3]}], "GW（每年新增，日曆年）", ymin=0),
          _raw27() + f"模型讀 {SILV}（2026-12-26；前一版 2026–2029 年基準是 23.4／30.5／34.5／33.5 GW）。與上游現行基準（產生日 {ST['generated']}，換算值來自 Wattonomics {ST['wattonomics_version']}）逐年比對：{'四年的基準與換算值都相同' if same else '有差異，模型讀數已過期'}。",
          "Coord!B6:C9、I6:I9；siliconomics/data/baseline_status.json。")
two = []
for lab, r, d in [("NVIDIA 認列顆數 FY2028（百萬顆，基準情境）", 14, 2), ("NVIDIA 認列顆數 FY2029（百萬顆）", 15, 2), ("營收 FY2028（十億美元，基準情境）", 17, 0), ("營收 FY2029（十億美元）", 18, 0), ("EPS FY2028（美元，基準情境）", 23, 2), ("EPS FY2029（美元）", 24, 2), ("12 個月後前瞻 EPS（美元，情境加權）", 29, 2), ("DCF 目標價（美元）", 30, 2), ("同業比較目標價（美元）", 31, 2), ("加權目標價（美元）", 32, 2)]:
    a, b, dd = N("表11", f"{lab} 現行", "Coord", f"B{r}"), N("表11", f"{lab} 另一側", "Coord", f"C{r}"), N("表11", f"{lab} 差", "Coord", f"D{r}")
    two.append([lab, fmt(a, d), fmt(b, d), spct(dd)])
two.append(["上檔空間", spct(up), spct(up_alt), "—"])
two.append(["<b>評等</b>", f"<b>{rating(up)}</b>", f"<b>{rating(up_alt)}</b>", "相同" if rating(up) == rating(up_alt) else "不同"])
t11 = tcard("t11", "表 11", "兩種「量」的讀數，一路算到目標價差多少？",
           f"顆數少 {pct(-units_dn)} → 基準情境營收少約 {pct(-wb.raw('Coord', 'D17'))} → 加權目標價 {fmt(tp, 0)} → <b>{fmt(tp_alt, 0)} 美元（{spct(wb.raw('Coord', 'D32'))}）</b>。目標價的降幅比顆數小，是因為樂觀情境不動（權重 30%），只有基準與保守情境跟著調。",
           table(["項目", "現行基準讀數", "資料中心層讀數", "差距"], two),
           "另一側讀數的做法：把 2027–2029 年產業新增 GW 換成 Wattonomics 換算值，各平台顆數等比例下調，整本重算（模型 Coord 頁；試算" + S("表11", "快照狀態", "Coord", "B74") + "）。若假設缺口全由 NVIDIA 一家吸收，缺口大於 NVIDIA 全部顆數，模型判定不可行。",
           "Coord!B14:D33、B74。")
c0a, c0b = N("表12", "主讀數差距", "Coord", "F163"), N("表12", "第二讀數差距", "Coord", "F164")
rec = [
    ["FY2027 前三季資料中心營收累計（十億美元）", fmt(N("表12", "公司實績累計", "Coord", "D163"), 1), fmt(N("表12", "層級同期間", "Coord", "E163"), 1), spct(c0a), "公司實績 對 Siliconomics 隱含值；" + esc(S("表12", "主讀數狀態", "Coord", "G163"))],
    ["最近一季年化（十億美元）", fmt(N("表12", "Q3 年化", "Coord", "D164"), 1), fmt(N("表12", "層級全年", "Coord", "E164"), 1), spct(c0b), "公司實績 對 Siliconomics 隱含值；" + esc(S("表12", "第二讀數狀態", "Coord", "G164"))],
    ["FY2028 營收（十億美元）", fmt(N("表12", "模型 B FY2028 營收", "Recon", "E7"), 0), fmt(N("表12", "共識推算", "Recon", "B7"), 0), spct(N("表12", "對共識", "Recon", "F7")), "模型基準情境 對 市場共識推算（Interested-party）"],
    ["FY2028 營收年增", pct(N("表12", "模型 B 年增", "Recon", "E6"), 1), pct(N("表12", "公司說法", "Recon", "B6")), spct(N("表12", "年增差", "Recon", "F6"), 1).replace("%", "") + " 個百分點", "模型基準情境 對 公司第三季法說說法（逐字稿；只作對照）"],
    ["FY2028 EPS（美元）", fmt(N("表12", "模型 B EPS", "Recon", "E10"), 2), fmt(N("表12", "共識 EPS", "Recon", "B10"), 2), spct(N("表12", "EPS 差", "Recon", "F10")), "模型基準情境 對 市場共識"],
    ["FY2028 毛利率", pct(N("表12", "模型 B 毛利率", "Recon", "E8"), 1), pct(N("表12", "指引中點", "Recon", "B8"), 1), spct(N("表12", "毛利率差", "Recon", "F8"), 1).replace("%", "") + " 個百分點", "模型基準情境 對 公司指引 72%～73% 中點"],
]
t12 = tcard("t12", "表 12", "模型的數字，和公司實績、指引、共識對得上嗎？",
           f"<b>往回看</b>：公司前三季資料中心營收累計，比 Siliconomics 層級隱含值{'低' if c0a < 0 else '高'} {pct(abs(c0a), 1)}。但上游這次就是參考公司實績，把 2026 年的顆數改成認列口徑，所以對得上不算獨立的證據。最近一季年化則高 {spct(c0b)}，超過 ±15% 門檻，因為營收一季比一季高；模型判定為「{S('表12', 'C0 判定', 'Coord', 'G165')}」。<b>往前看</b>：模型 FY2028 營收比共識 {spct(wb.raw('Recon', 'F7'))}、EPS {spct(wb.raw('Recon', 'F10'))}，營收年增比公司說法低 {fmt(-wb.raw('Recon', 'F6') * 100, 0)} 個百分點。<b>模型的獲利估得比市場保守；採用的本益比 {fmt(pe_peer * rm, 1)} 倍也略低於共識目標價隱含的 {fmt(wb.raw('Val', 'C46'), 1)} 倍，但比現價的 {fmt(px / eps_ntm, 1)} 倍高很多。</b>",
           table(["項目", "左：模型或公司實績", "右：對照值", "左相對右", "比的是什麼"], rec),
           "層級隱含值＝Siliconomics 的 NVIDIA 成本等值 GW × 每 GW 的 NVIDIA 營收內容，換算到相同期間。判定門檻 ±15%：兩個讀數都超過才算對帳中，只有一個超過是時差邊界。指引與共識只作對照，模型不為了對上而調參數。",
           "Coord!D163:G165；Recon!B6:F10。")
sec8 = sec("s8", "8　對帳", "三層取值方向：Tokenomics → Wattonomics → Siliconomics → 個股。NVIDIA 讀 Siliconomics。") + c9 + t11 + t12

# ───────── 9 資料狀態 ─────────
chk = [("自由現金流各列加總（基準情境）", "DCF", "C63"), ("折現率由輸入重算", "DCF", "C95"), ("淨現金對資產負債表", "DCF", "C96"), ("情境權重合計 − 1", None, None), ("兩讀數快照與現行比值 2027", "Coord", "B70"), ("兩讀數快照與現行比值 2028", "Coord", "B71"), ("快照目標價 − 本檔目標價", "Coord", "B73"), ("層級讀數：採用值 − 層級值", "Coord", "E124")]
chk_rows = []
for nm, sh, ce in chk:
    v = N("表13", nm, "Val", "B51") - 1 if sh is None else N("表13", nm, sh, ce)
    chk_rows.append([nm, f"{v:.2g}", '<span class="good">通過</span>' if abs(v) < 1e-6 else '<span class="bad">不為 0</span>'])
dates = []
for r in range(76, 82):
    dates.append([esc(S("表14", f"資料項 {r}", "README", f"A{r}").replace(" rf", "").replace(" cons_tp", "")), esc(S("表14", f"資料日 {r}", "README", f"B{r}"))])
dates = [["股價與同業股價", px_date]] + dates
t13 = tcard("t13", "表 13", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}，敏感度快照狀態 <b>{status}</b>。股價是 {px_date} 收盤；但無風險利率、歷史倍數與共識目標價還停在 10 月下旬，同業共識 EPS 最早一家是 11 月中，資產負債表是 2026-07-26 那一季。",
           table(["核對列（應為 0）", "值", "結果"], chk_rows) + table(["資料項", "資料日期"], dates, num_from=9),
           "核對列取自模型 DCF、Val、Coord 頁。資料日期取自模型 README 頁的資料基準日表（股價一列改列每週換價後的實際收盤日）。",
           "DCF!C63、C95、C96；Val!B51；Coord!B70:B73、E124；README!A76:B81；Sens!D983:D984。")
cmp_f = N("占比風險", "快速下降 同業比較", "Sens", f"E{shr['快速下降'][4]}")
tp_f_ly = reg(P, "占比風險", "快速下降且倍數比用最近一年", w_dcf * shr["快速下降"][3] + (1 - w_dcf) * cmp_f * r_last, "本頁計算：Sens 頁末占比快速下降案的 DCF 與同業比較 × 最近一年倍數比")
inval = box("什麼情況會改變「中立」（可觀察）", [
    f"<b>往上（買進）：</b>股價跌到 {fmt(tp / 1.25, 1)} 美元以下，或出貨量比模型多約 {pct(du_buy)}（多一成是 {fmt(tp_u11, 0)} 美元）。NVIDIA 的市場本益比本身上升不會觸發：股價已經跟著漲了。它目前是同業的 {fmt(rm_now, 2)} 倍；若一直停在這裡，目標價約 {fmt(tp_now, 0)} 美元、{rating(U(tp_now))}。",
    f"<b>往下（占比流失）：</b>2028、2029 年顆數比模型少 20%、30% 時，目標價 {fmt(shr['快速下降'][0], 0)} 美元（{spct(shr['快速下降'][1], 0)}），仍是{shr['快速下降'][2]}；同時本益比又停在最近一年的 {fmt(r_last, 2)} 倍，是 {fmt(tp_f_ly, 0)} 美元（{spct(U(tp_f_ly), 0)}，{rating(U(tp_f_ly))}）。可觀察：Broadcom 的客製晶片營收與承諾、大型雲自用晶片的出貨、NVIDIA 對非大型雲客戶的營收成長。",
    f"<b>量</b>：FY2027 第四季財報（約 2027 年 2 月）營收對照公司指引 {fmt(N('失效', 'Q4 指引', 'Hist', 'C105'), 0)} 十億美元；年底存貨對照 {fmt(wb.raw('Recon', 'B85'), 0)}～{fmt(wb.raw('Recon', 'B84'), 0)} 十億美元。存貨偏高＝承諾多於需求。",
    f"<b>毛利率</b>：FY2028 實際毛利率是否達公司指引下緣 72%；模型基準情境 {pct(gm28B, 1)}。",
    f"<b>只剩現金流折現</b>：完全不採同業比較法時，目標價 {fmt(tp_dcf, 0)} 美元（{spct(U(tp_dcf), 0)}），是{rating(U(tp_dcf))}；量再換成資料中心層讀數為 {fmt(dcf_alt, 0)} 美元（{spct(U(dcf_alt))}），{rating(U(dcf_alt))}。",
])

PE4 = reg(P, "待決定", "拿掉 Broadcom 的同業中位數", statistics.median(wb.raw("Val", f"C{r}") for r in (27, 29, 30, 31)), "本頁計算：Val!C27、C29:C31 的中位數")
tp_x = reg(P, "待決定", "拿掉 Broadcom 的加權目標價", w_dcf * tp_dcf + (1 - w_dcf) * PE4 * rm * eps_ntm, "本頁計算")
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
    f"<b>基準要不要改用資料中心層讀數。</b>模型基準採 {SILV} 的基準（2028 年 {fmt(gw_base[2], 1)} GW），資料中心層換算值（{fmt(gw_alt[2], 1)} GW）只放在另一側讀數。上游這次把 2026–2029 年都下修了，兩層仍有差距，所以兩個讀數照舊並列。若改用較低讀數，目標價約 {fmt(tp_alt, 0)} 美元，評等{"不變" if rating(up_alt) == rate else "變成" + rating(up_alt)}。預設：維持，不在個股單獨改基準。",
    f"<b>逾期的市場資料。</b>無風險利率與共識目標價停在 10 月下旬，資產負債表停在 7 月底那一季。同業中位數剛好就是 Broadcom 一家的倍數（{fmt(pe_peer, 1)} 倍）；若拿掉 Broadcom，其餘四家的中位數是 {fmt(PE4, 1)} 倍，加權目標價約 {fmt(tp_x, 0)} 美元（{spct(U(tp_x), 0)}，{rating(U(tp_x))}）。預設：下次改版一併更新。",
    f"<b>遠年的占比偏樂觀。</b>模型隱含 NVIDIA 在加速器金額裡的占比 2028 年 {pct(sh28)}、2029 年 {pct(sh29)}，靠的是 Rubin Ultra 的高單價；另行按買家估的 2030 年是約 {pct(SHARE30[0])}（{pct(SHARE30[1])}～{pct(SHARE30[2])}，多為假設，信心中等偏低）。這項下行沒有放進每股盈餘，只列為風險。",
    f"<b>NVIDIA 與同業的 EPS 期間差一年。</b>模型算「現價是同業倍數的 {fmt(rm_now, 2)} 倍」時，NVIDIA 用 12 個月後起算的一年 EPS（{fmt(eps_ntm, 2)} 美元），同業用現在起算的一年。若 NVIDIA 改用 FY2028 EPS（基準情境 {fmt(wb.raw('PL', 'E316'), 2)} 美元），現價是 {fmt(wb.raw('Val', 'C58'), 1)} 倍、約為同業的 {fmt(reg(P, '待決定', 'FY2028 EPS 口徑的倍數比', wb.raw('Val', 'C58') / pe_peer, '本頁計算：Val!C58 ÷ Val!B33'), 2)} 倍。兩種算法現在幾乎一樣，但期間不同的口徑問題還在。預設：檢查規格後再決定要不要改。",
], cls="pend")
risk = box("沒有進目標價的風險", [
    f"<b>ASIC 搶走占比（最重要）：</b>模型的每股盈餘沒有反映占比下降。占比緩降（2028、2029 年顆數少 7%、13%）目標價 {fmt(shr['緩降'][0], 0)} 美元（{spct(shr['緩降'][1], 0)}）；快速下降（少 20%、30%）{fmt(shr['快速下降'][0], 0)} 美元（{spct(shr['快速下降'][1], 0)}）。兩者都是中立，但快速下降時上檔就沒有了。比例都是假設，而且兩案的占比都還沒跌到另行估計的 {pct(SHARE30[0])}，所以不是最壞情況。",
    "中國出口管制與 H200 授權：基準假設中國資料中心營收為 0，只放敏感度（每年加 10～40 十億美元，目標價 " + spct(N("風險", "中國 10", "Sens", "D1003")) + "～" + spct(N("風險", "中國 40", "Sens", "F1003")) + "）。",
    "客戶集中：10-Q 揭露多家直接客戶各占營收一成以上，未建模。",
    f"客戶融資、擔保與延長付款：未建模。第三季應收帳款 {fmt(N('風險', '應收帳款', 'Hist', 'C108'), 0)} 十億美元；非上市權益證券減損與未實現損失 {fmt(N('風險', '權益證券減損', 'Hist', 'C109'), 1)} 十億美元。",
    "CoWoS 與 HBM 供給上限：讀 Siliconomics 的共用顆數與價格，不在個股另估。",
])
sec9 = sec("s9", "9　資料狀態") + t13 + inval + pend + risk

# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p><b>中立，但離買進只差 {fmt(gap, 1)} 個百分點。</b>加權目標價 <b>{fmt(tp, 1)} 美元</b>，比 {px_date} 收盤 {fmt(px, 2)} 美元高 {pct(up, 1)}；買進門檻是 25%（{fmt(flip, 1)} 美元）。</p>"
          f"<p>同業比較用和同業一樣的本益比（{fmt(pe_peer, 1)} 倍），是 {fmt(tp_cadj, 0)} 美元（{spct(U(tp_cadj), 0)}）；只看現金流是 {fmt(tp_dcf, 0)} 美元（{spct(U(tp_dcf), 0)}）。兩法各半。</p>"
          f"<p><b>沒有算進去的風險：ASIC 搶走占比。</b>若占比快速下降，目標價是 {fmt(shr['快速下降'][0], 0)} 美元（{spct(shr['快速下降'][1], 0)}），上檔就沒有了。</p>")
len_check(banner, [])
obs = [
    f"<b>評等：{rate}。</b>上檔 {spct(up)}，貼近買進界線：股價再跌 {pct(-px_buy, 1)} 就會變成買進，所以不要把中立讀成看壞；換價時評等可能來回跳。",
    f"<b>為什麼只給和同業一樣的本益比？</b>過去十年 NVIDIA 是同業的 {fmt(rm_h, 2)} 倍，但最近一年（到 10 月）的中位數只有 {fmt(ratio[9], 2)} 倍，現在更低，最近 {n_below} 年都低於 {fmt(rm_h, 2)}。溢價會不會回來沒有證據；若回到 {fmt(rm_h, 2)} 倍，目標價是 {fmt(tp_hist, 0)} 美元（{rating(U(tp_hist))}）。",
    f"<b>兩個方法方向相反。</b>現金流折現 {fmt(tp_dcf, 0)} 美元，三個情境 {fmt(min(dS), 0)}～{fmt(max(dS), 0)}，只有 {n_dcf_up} 個高於現價；同業比較 {fmt(tp_cadj, 0)} 美元。上檔全部來自同業比較。",
    f"<b>獲利在 FY2028 見頂。</b>基準情境每股盈餘 FY2028 {fmt(epsB[2], 2)}、FY2029 {fmt(epsB[3], 2)}、FY2030 {fmt(epsB[4], 2)} 美元，因為全產業新增電力不再成長、新晶片每顆又更耗電。模型 FY2028 比市場共識低 {pct(-wb.raw('Recon', 'F10'), 0)}。量再少一成，目標價 {spct(wb.raw('Sens', 'D996'))}，評等{'不變' if rating(U(tp * (1 + wb.raw('Sens', 'D996')))) == rate else '會變'}。",
    f"<b>占比下降還沒放進盈餘。</b>模型隱含的加速器金額占比 2029 年是 {pct(sh29)}（只算晶片模組），另行估計 2030 年約 {pct(SHARE30[0])}（整套系統，多為假設）。占比緩降時目標價 {fmt(shr['緩降'][0], 0)} 美元，快速下降時 {fmt(shr['快速下降'][0], 0)} 美元，都是中立。最需要觀察大型雲自用晶片與 Broadcom 客製晶片的出貨；2027 年 2 月第四季財報的營收（指引 {fmt(wb.raw('Hist', 'C105'), 0)} 十億美元）與年底存貨。",
]
len_check("", obs)

tiles = [
    ("現價", fmt(px, 2), "美元", f"{px_date} 收盤"),
    ("加權目標價", fmt(tp, 0), "美元", f"上檔 {spct(up, 0)}"),
    ("現金流折現", fmt(tp_dcf, 0), "美元", f"{spct(U(tp_dcf), 0)}｜{rating(U(tp_dcf))}"),
    ("同業比較", fmt(tp_cadj, 0), "美元", f"與同業同本益比 {fmt(pe_peer, 1)} 倍"),
    ("量換低後的目標價", fmt(tp_alt, 0), "美元", f"{spct(up_alt, 0)}｜{rating(up_alt)}"),
    ("市場共識目標價", fmt(tp_cons, 0), "美元", "賣方平均，只對照"),
]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v2.4（從底層資料重做；12 月 28 日本益比改為與同業相同後重出）｜模型 {ver}｜現價日 {px_date}｜讀 {SILV}｜金額單位：十億美元；每股：美元"
foot = (f"資料：{wb.rel}（個股模型計算程式的輸出）與上游現行基準（產生日 {ST['generated']}）。"
        f"本頁所有數字由程式自上述資料讀出或換算；唯一例外是 2030 年占比 {pct(SHARE30[0])}（{pct(SHARE30[1])}～{pct(SHARE30[2])}），取自本研究 2026 年 12 月 28 日另做的買家別推算，不在模型裡；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含借券、流通量與時點的判斷。")
out = page(f"NVIDIA（NVDA）個股閱讀頁", sub, rate, banner, tiles, obs, navs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
