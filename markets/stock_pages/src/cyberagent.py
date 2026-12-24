"""CyberAgent（4751）個股閱讀頁 v1.0。用法：python3 cyberagent.py 輸出.html 清單.json（在 company-models 根目錄執行）。"""
import csv, sys
from swp import *

P = "CyberAgent"
s = S(P, "software_ai/cyberagent/dist/*CyberAgent個股模型_v*.xlsx", "日圓", "十億日圓", 1249.0, "2026-12-23",
      "software_ai/data/px/closes_20261223.csv（Yahoo Finance 日線收盤；AI 軟體地圖每週換價）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

px = N("橫幅", "模型現價（2026-12-23）", "Val", f"B{A('Val', 9, '現價')}")
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 8, '目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 6, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價（分部股價營收比加總）", "Val", f"B{A('Val', 7, 'Comparable 目標價')}")
cons = N("估值", "市場共識目標價（10-22，決算前）", "Val", f"B{A('Val', 10, '市場共識目標價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 17, '投資建議')}")
conf = Sx("橫幅", "評等信度", "Val", f"B{A('Val', 18, '評等信度')}")
gate = Sx("對帳", "收支關卡判定", "Val", f"B{A('Val', 15, '收支關卡判定')}")
up = calc("橫幅", "上檔空間（最新收盤）", U(tp), "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up)
assert gate.startswith("通過") and rate_m == rating(tp / px - 1)
tpS = [N("表2", f"情境目標價 {nm}", "Val", f"B{A('Val', r, f'情境 {c} 目標價')}") for nm, r, c in zip(SC, (86, 87, 88), "ABC")]
cmpS = s.row("表2", "同業比較每股", "Val", A("Val", 75, "每股價值（日圓，目標時點"), "BCD", SC)
dcfS = s.row("表2", "現金流折現每股（12 個月後）", "Val", A("Val", 52, "DCF 情境價值推到 12 個月後"), "BCD", SC)
tvs = N("表2", "終值占企業價值（基準）", "Val", f"C{A('Val', 45, '永續價值占 EV')}")
_wr = A("Val", 39, "本情境 WACC")          # 三情境 DCF 實際用的折現率（可轉債換股的情境，可轉債算股權）；第 30 列只供換股判斷與反向 DCF
wacc = N("估值", "折現率", "Val", f"B{_wr}")
assert all(abs(raw("Val", f"{c}{_wr}") - wacc) < 1e-9 for c in "CD")
_conv = all(raw("Val", f"{c}{A('Val', 38, '轉換公司債是否轉換')}") == 1 for c in "BCD")
beta = N("估值", "β", "Val", f"B{A('Val', 22, 'β')}")
ps_own = N("估值", "現行股價營收比", "Val", f"B{A('Val', 109, '本公司現行 P/S')}")
ps_peer = N("估值", "同業中位股價營收比（分部加權）", "Val", f"B{A('Val', 110, '同業中位 P/S 依三營運分部營收加權')}")
rel_now = N("估值", "現行股價營收比 ÷ 同業", "Val", f"B{A('Val', 111, '本公司現行 P/S ÷ 加權同業中位 P/S')}")
rel_m = N("估值", "模型相對倍數（加權）", "Val", f"B{A('Val', 112, '歷史相對倍數 rel_mult 的加權平均')}")
gap_mul = N("估值", "兩法落差：倍數", "Val", f"B{A('Val', 99, '其中：倍數')}")
gap_all = N("估值", "兩法落差合計", "Val", f"B{A('Val', 98, '落差＝Comparable 每股 − DCF 每股')}")
om_imp = N("表4", "現價隱含 FY2029–33 營業利益率", "RevDCF", f"B{A('RevDCF', 9, '現價隱含 FY2029–FY2033 營業利益率')}")
om_mod = N("表4", "模型 FY2029–33 平均營業利益率", "RevDCF", f"B{A('RevDCF', 10, '模型情境 B FY2029–FY2033 平均營業利益率')}")
opm_need = N("表4", "支持現價所需的全公司營業利益率調整", "Recon", f"C{A('Recon', 19, '支持現價所需的調整')}")
# 對帳：公司指引
gd = {}
for r, nm in ((5, "合併營收"), (6, "合併營業利益"), (7, "歸屬母公司淨利"), (8, "EPS")):
    A("Recon", r, nm)
    gd[nm] = (N("表8", f"FY2027 {nm} 模型", "Recon", f"C{r}"), N("表8", f"FY2027 {nm} 公司指引", "Recon", f"D{r}"), N("表8", f"FY2027 {nm} 差距", "Recon", f"E{r}"))
g_oi = calc("命題", "FY2027 營業利益指引對 FY2026 實績", gd["合併營業利益"][1] / N("命題", "FY2026 營業利益實績", "PL", "E62") - 1, "Recon!D6 ÷ PL!E62 − 1")
g_rv = calc("命題", "FY2027 營收指引對 FY2026 實績", gd["合併營收"][1] / N("命題", "FY2026 營收實績", "PL", "E52") - 1, "Recon!D5 ÷ PL!E52 − 1")
gm_flip = N("重點觀察", "遊戲成長率的評等分界（加權目標價＝模型現價 × 1.25）", "Recon", f"C{A('Recon', 22, '買進與中立的分界')}")
gm_base = N("重點觀察", "遊戲成長率 FY2027 模型基準", "Recon", "D22")
gm_cum = N("命題", "遊戲營收 FY2033 對 FY2026 累計增幅", "Val", f"B{s.find('Val', '遊戲營收 FY2033E')}")
ps_dts = N("估值", "電通現行股價營收比", "Val", f"B{s.find('Val', '電通現行 P/S')}")
nci_sh = N("估值", "非控制權益占整個股權價值比例", "In", f"E{s.find('In', 'nci_ev')}")
AR = [("DCF 按獲利占比扣整個股權價值，同業比較不扣（本版）", "本版：DCF 按整個股權價值的比例扣"), ("同業比較仍扣少數股權帳面", "Comparable 仍扣非控制權益帳面"), ("現金流折現仍只扣帳面 1.5 倍", "DCF 仍只扣帳面 1.5 倍"),
      ("兩個方法都用舊做法", "兩條腿都用舊做法"), ("現金流折現只按企業價值扣，淨現金全算母公司股東的", "非控制權益只按企業價值扣"), ("現金流折現改用本益比估少數股權（口徑不一致，只作參考）", "非控制權益改用公司自己的本益比估"), ("廣告分部直接用電通現行股價營收比", "廣告分部直接用電通")]
alts = [(nm, *(N("表2b", f"{nm}：{h}", "Val", f"{c}{s.find('Val', pre)}") for h, c in (("加權", "B"), ("現金流折現", "E"), ("同業比較", "F")))) for nm, pre in AR]
alt_cmp, alt_dcf, alt_old, alt_eq, alt_pe, alt_dts = (x[1] for x in alts[1:])
be_beta = N("重點觀察", "β 的評等分界（加權目標價＝模型現價 × 1.25）", "Recon", f"C{A('Recon', s.find('Recon', 'β 的評等分界'), 'β 的評等分界')}")
pe_tp = N("估值", "目標價隱含 FY2027 本益比", "Val", f"B{s.find('Val', '加權目標價隱含 FY2027E 本益比')}")
pe_px = calc("估值", "最新收盤隱含 FY2027 本益比", pe_tp * s.px2 / tp, "Val 目標價隱含本益比 × 最新收盤 ÷ 加權目標價")
gap = calc("橫幅", "上檔與買進門檻 25% 的差（百分點）", (up - 0.25) * 100, "上檔空間 − 25%")
near = f"只比買進門檻高 {fmt(gap, 1)} 個百分點" if rate == "買進" and gap < 5 else f"比買進門檻{'高' if gap >= 0 else '低'} {fmt(abs(gap), 1)} 個百分點"
FY25 = "software_ai/cyberagent/data/facts_cyberagent.csv（有價證券報告書 FY2025，關係公司表）"
_F = {r["指標"]: float(r["數值"]) for r in csv.DictReader(open("software_ai/cyberagent/data/facts_cyberagent.csv", encoding="utf-8-sig")) if r["指標"].startswith("Cygames")}
cy_v, cy_na = reg(P, "重點觀察", "Cygames 母公司表決權比例（%）", _F["Cygames：母公司表決權比例"], FY25), reg(P, "重點觀察", "Cygames 淨資產（百萬日圓，2025-09-30）", _F["Cygames：淨資產"], FY25)
cy_min = calc("重點觀察", "Cygames 少數股東對應的淨資產（億日圓）", cy_na / 100 * (1 - cy_v / 100), "淨資產 ×（1 − 表決權比例）")
gm_txt = lambda x: f"低於約 {x} 就不到買進" if up > 0.25 else f"要到約 {x} 才升為買進"
om_wb = calc("命題", "整本反解：現價成立的長期營業利益率", om_mod + opm_need, "RevDCF!B10 + Recon!C19")
om_g = calc("命題", "FY2027 指引隱含營業利益率", gd["合併營業利益"][1] / gd["合併營收"][1], "Recon!D6 ÷ Recon!D5")
assert "FY2026 初期營業利益 50–60 十億日圓，實績 77.2" in str(raw("Recon", "A2"))
assert "逾六成" in str(raw("README", "C35")) and "21.6%" in str(raw("README", "A31")) and "僅 1 款" in str(raw("README", "A45"))
assert "3.8%" in str(raw("README", "A4"))

# 損益與分部（情境 B）
Y = [f"FY{y}" for y in range(2024, 2034)]
COLS = "CDEFGHIJKL"
B0 = 43  # 情境 B 區塊起點（Media&IP 列）
med = s.row("圖6", "Media&IP", "PL", A("PL", 43, "Media&IP"), COLS, Y)
ad = s.row("圖6", "インターネット広告", "PL", A("PL", 48, "インターネット広告"), COLS, Y)
gm = s.row("圖6", "ゲーム", "PL", A("PL", 49, "ゲーム"), COLS, Y)
rev = s.row("表5", "合併營收", "PL", A("PL", 52, "合併營收"), COLS, Y)
oi = s.row("表5", "營業利益", "PL", A("PL", 62, "營業利益"), COLS, Y)
om = s.row("表5", "營業利益率", "PL", A("PL", 73, "營業利益率"), COLS, Y)
g_gm26 = calc("命題", "FY2026 遊戲營收年增", gm[2] / gm[1] - 1, "PL!E49 ÷ PL!D49 − 1")
ai_ero = s.row("圖7", "AI 侵蝕（搜尋分流）", "PL", A("PL", 45, "AI 侵蝕"), "FGHIJKL", Y[3:])
ai_chat = s.row("圖7", "AI 增量（聊天介面廣告回收）", "PL", A("PL", 46, "AI 增量：聊天介面"), "FGHIJKL", Y[3:])
ai_opt = s.row("圖7", "AI 增量（優化帶動預算）", "PL", A("PL", 47, "AI 增量：優化"), "FGHIJKL", Y[3:])
ai_oi = {k_: N("圖7", f"FY2033 AI 淨效果（營業利益）{k_}", "Val", f"{c}{A('Val', 94, 'AI 淨效果（營業利益）FY2033E')}") for k_, c in (("A", "B"), ("B", "C"), ("C", "D"))}

s.sens()
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
r_gm = R("gmg27", "低")
tp_gm = byr[r_gm]["tp"]
tp_omg = byr[R("om_game", "低")]["tp"]
tp_beta = byr[R("beta", "高")]["tp"]
tp_rel1 = byr[R("rel_media、rel_game", "組合")]["tp"] if any(x["key"] == "rel_media、rel_game" and x["side"] == "組合" and "1.00" in x["name"] for x in s.sens_rows) else None
s_all = next(x["r"] for x in s.sens_rows if x["name"].startswith("公司 FY2027 預想的營業利益率全期"))
s_35 = next(x["r"] for x in s.sens_rows if x["name"].startswith("遊戲成長 FY2027 為 3.5%（"))
tp_all, tp_35 = byr[s_all]["tp"], byr[s_35]["tp"]
RT = lambda v: f"{fmt(v, 0)} {UN}（{spct(U(v), 0)}，{rating(U(v))}）"
RT1 = lambda v: f"{fmt(v, 0)} {UN}（{spct(U(v), 1)}，{rating(U(v))}）"
tp_inv, tp_pso, tp_psg, tp_cbd = (next(x["tp"] for x in s.sens_rows if x["name"].startswith(p)) for p in ("β 只用 Investing.com", "相對倍數只用 P/S 讀數", "相對倍數只用 PSG 讀數", "轉換公司債三情境都當債務"))
picks = [("2027 年遊戲成長取低", r_gm), ("遊戲分部營業利益率取低", R("om_game", "低")), ("β 取高（折現率升）", R("beta", "高")),
         ("現金流折現權重降低", R("w_dcf", "低")), ("公司指引的利益率全期不回升", s_all), ("2027 年遊戲成長 3.5%", s_35), ("廣告分部營業利益率取低", R("om_ad", "低")), ("搜尋型廣告占比取高（AI 分流多）", R("srch_sh", "高")),
         ("2027 年遊戲成長取高", R("gmg27", "高"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
op_dn = [x for x in op_fl if x["tp"] < tp]
op_upf = [x for x in op_fl if x["tp"] > tp]
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>{'會' if op_fl else '營運面不會'}。營運面有 {len(op_upf)} 個換法讓評等往上、{len(op_dn)} 個往下。</b>2027 年遊戲成長取低（−8%）：加權目標價 {fmt(tp_gm, 0)} {UN}（{spct(U(tp_gm))}）；遊戲分部利益率取低 {fmt(tp_omg, 0)}（{spct(U(tp_omg))}）。估值面 β 取高也到 {fmt(tp_beta, 0)}（{rating(U(tp_beta))}）。以最新收盤算，會改評等的共 {len(flips)} 個。",
          ch1,
          f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用最新收盤 {fmt(s.px2, 1)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。CyberAgent 不在晶片與資料中心層的覆蓋內，沒有「量換低」的讀法。",
          "Val!B8；Sens 頁各案。")

RS = "研究包（公司決算短信；FY2025 初期指引取自第三方簡報轉載，未回原檔）"
gh = {"FY2025 初期指引": reg(P, "圖1", "FY2025 初期營業利益指引（約）", 42.0, RS), "FY2025 實績": reg(P, "圖1", "FY2025 營業利益實績", 71.7, RS),
      "FY2026 初期指引（中點）": reg(P, "圖1", "FY2026 初期營業利益指引中點（50–60）", 55.0, RS), "FY2026 實績": oi[2],
      "FY2027 初期指引": gd["合併營業利益"][1], "FY2027 模型": gd["合併營業利益"][0]}
assert abs(oi[1] - 71.7) < 0.06 and abs(oi[2] - 77.2) < 0.06, (oi[1], oi[2])
gmom = {y: reg(P, "命題", f"遊戲分部營業利益率 {y}", v, "模型 In 頁 om_game 說明（分部營業利益 ÷ 分部營收）") for y, v in (("FY2024", 0.156), ("FY2025", 0.277), ("FY2026", 0.216))}
assert "27.7%" in open("software_ai/cyberagent/data/inputs/in.csv", encoding="utf8").read()
c0 = card("c0", "圖 1｜本頁最重要的一張", "公司說 FY2027 營業利益會少 15%。過去兩年，它年初的說法準嗎？",
          f"<b>都偏低很多，但不能當成慣例。</b>FY2025 年初說約 42、實際 71.7；FY2026 年初說 50–60、實際 {fmt(oi[2], 1)} {MU}。FY2025 上修是因為兩款新作命中（公開報導），FY2026 也有新作熱賣；FY2027 新作只有 1 款，不能直接推論公司又在保守。"
          f"模型 FY2027 已照公司指引的利益率計算，得出 {fmt(gd['合併營業利益'][0], 1)}；FY2028 起才讓利益率回到 FY2026。",
          hbar_chart(list(gh.items()), MU, colors=["#9aa0a6", C[0], "#9aa0a6", C[0], "#9aa0a6", C[1]], ml=230),
          "灰色＝公司年初的營業利益指引，藍色＝實績，橘色＝模型。FY2025 的初期指引取自第三方簡報轉載，沒有回到公司原檔核對 " + TG("Interested-party") + "。FY2025 上修的原因見 gamebiz 報導（兩款新作命中）。公司沒有說明 FY2027 減益的原因，也沒有給分部指引。",
          "PL!D62、E62；Recon!B6、D6；模型研究包。")
T1 = [["利益率 FY2028 起回到 FY2026 的水準（上檔的主要來源）",
       f"FY2027 採公司指引；FY2029–33 平均營業利益率 {pct(om_mod, 1)}",
       f"FY2026 實績 {pct(om[2], 1)}；公司 FY2027 指引約 {pct(om_g, 1)}；現價只要約 {pct(om_wb, 1)}（整本反解；只看現金流折現是 {pct(om_imp, 1)}） " + TG("Verified") + "／" + TG("Interested-party"),
       f"公司沒有說減益是一次性還是長期。如果指引的利益率全期都不回升，目標價是 {RT(tp_all)}"],
      ["遊戲在新作高峰之後還能再成長",
       f"FY2027 {spct(gm_base, 1)}，之後逐年放慢到 1%；到 FY2033 累計再增加 {pct(gm_cum, 0)}",
       f"FY2026 {spct(g_gm26, 0)}，靠 7 月上市的 hololive Dreams；FY2027 新作只有 1 款、FY2028 計畫 2 款。公司合併營收指引 {spct(g_rv, 1)}，高於模型的 {spct(rev[3] / rev[2] - 1, 1)} " + TG("Assumed") + "／" + TG("Interested-party"),
       f"<b>最弱的一環。</b>成長率{gm_txt(pct(gm_flip, 1))}；3.5% 時 {RT(tp_35)}"],
      ["遊戲的利潤率不是高峰（占分部營業利益六成以上）",
       f"遊戲利潤率用 FY2026 的 {pct(gmom['FY2026'], 1)}",
       f"FY2024 {pct(gmom['FY2024'], 1)}、FY2025 {pct(gmom['FY2025'], 1)}、FY2026 {pct(gmom['FY2026'], 1)} " + TG("Verified"),
       "模型取的是三年的中間值，不是最好的一年。但遊戲靠新作命中，波動大"],
      ["AI 對它的影響很小（不是一檔 AI 題材股）",
       f"FY2033 AI 對營業利益的淨效果 {fmt(ai_oi['B'], 1)} {MU}（基準）",
       "公司只說自建 AI 代理、開始販售聊天介面廣告，沒有金額 " + TG("Assumed"),
       "沒有證據，但也不重要：廣告利潤率低，AI 分流或增量對利潤的影響都小。決定漲跌的是遊戲與利潤率"]]
t1 = tcard("t1", "表 1", "上檔靠哪四個命題？已公布的數字站在哪一邊？",
           f"<b>關鍵是減益之後利益率能否回升，以及遊戲能否在高峰上再成長。</b>前者只有歷史實績可參考，後者是假設；營運面有 {len(op_fl)} 個換法會改變評等，所以信度低。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "實績取自公司決算短信（2026-11-11）；指引與新作計畫是公司的說法。", "In 頁 om_game、opm27、gmg27；PL；Recon；RevDCF!B9、B10；Val!C94；Sens。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>CyberAgent 有三個事業：網路廣告（營收最大、利潤率約 4%）、遊戲（占分部營業利益六成以上）、Media&IP（ABEMA）。FY2026 遊戲營收因新作上市大增 {pct(g_gm26, 0)}，但遊戲利益持平，獲利成長主要來自 Media&IP。公司預期 FY2027 營收 {spct(g_rv, 1)}、營業利益 {spct(g_oi, 1)}。AI 對利潤的影響很小。"
           f"現價（模型現價日收盤反解，其他假設不變）相當於長期營業利益率約 {pct(om_wb, 1)}，也就是市場認為利益率{'連公司指引的 ' + pct(om_g, 1) + ' 都守不住' if om_wb < om_g else '停在公司指引的 ' + pct(om_g, 1) + ' 附近、不太會回升'}。模型 FY2027 照公司指引，FY2028 起讓利益率回到約 {pct(om_mod, 1)}，並讓遊戲營收在 FY2026 的高峰上到 FY2033 再增加 {pct(gm_cum, 0)} [Assumed]。這兩點成立，加權目標價是 {fmt(tp, 0)} {UN}（{spct(up)}，{rate}）。"
           f"<b>核心問題：FY2027 減益之後，利益率回得來嗎？</b>會計年度 9 月制（FY2027＝2026-10～2027-09）。") + c0 + t1 + c1

banner = (f"<p>CyberAgent 最新收盤 {fmt(s.px2, 1)} {UN}，模型加權目標價 <b>{fmt(tp, 0)} {UN}（{spct(up)}）</b>，{rate}，{near}，把握低：現金流折現 {spct(U(tp_dcf), 0)}、同業比較 {spct(U(tp_cmp), 0)}，方向相反。"
          f"少數股權按獲利占比扣掉整個股權價值的 {pct(nci_sh, 0)}；若淨現金全算母公司股東的，是 {RT1(alt_eq)}。轉換公司債視為轉換；若當債務，是 {RT1(tp_cbd)}。</p>")
obs = [f"<b>評等最弱的輸入是遊戲成長率，它是假設，不是公司數據。</b>FY2027 用 {pct(gm_base, 1)}、之後逐年放慢；成長率{gm_txt(pct(gm_flip, 1))}。3.5% 時 {RT(tp_35)}，−8% 時 {RT(tp_gm)}。",
       f"<b>少數股權要扣整個股權價值，不只扣企業價值。</b>最大的一塊是遊戲子公司 Cygames：母公司表決權 {fmt(cy_v, 1)}%，2025-09-30 淨資產 {fmt(cy_na / 100, 0)} 億日圓（有價證券報告書），少數股東對應約 {fmt(cy_min, 0)} 億。資產這麼大，集團現金不能全算母公司股東的（推論，公司未列 Cygames 的現金）。所以按獲利占比 {pct(nci_sh, 0)} 扣。",
       f"<b>{rate}是兩個方法平均出來的。</b>上檔全靠現金流折現 {fmt(tp_dcf, 0)} {UN}（{spct(U(tp_dcf), 0)}），同業比較只有 {fmt(tp_cmp, 0)} {UN}（{spct(U(tp_cmp), 0)}）。現金流折現的 β 只有 {fmt(beta, 2)}，{"降到約 " + fmt(be_beta, 2) + " 才升為買進" if up <= 0.25 else "升到約 " + fmt(be_beta, 2) + " 就不到買進"}；每股價值高於轉換價 1,507 日圓，所以轉換公司債視為轉換。相對倍數只用股價營收比讀數是 {RT1(tp_pso)}，只看成長調整後的讀數是 {RT1(tp_psg)}。目標價是 FY2027 每股盈餘的 {fmt(pe_tp, 1)} 倍，現價是 {fmt(pe_px, 1)} 倍。",
       f"<b>公司指引過去兩年都偏低，但不能當成慣例。</b>FY2025 上修靠兩款新作命中，FY2027 新作只有 1 款。指引的利益率如果全期不回升，目標價是 {RT(tp_all)}。",
       "<b>最需要觀察：</b>2027 年 2 月前後的 FY2027 第一季財報，看 hololive Dreams 上市半年後的營收、遊戲利潤率，以及公司是否說明減益的原因。"]

# ── 2 估值 ──
four = [("現金流折現", tp_dcf), ("同業比較（分部股價營收比加總）", tp_cmp), ("兩法各半（主要目標價）", tp), ("市場共識（10-22，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對最新收盤，各在哪裡？",
          f"<b>兩個方法差很大：現金流折現 {fmt(tp_dcf, 0)}（{spct(U(tp_dcf), 0)}）、同業比較 {fmt(tp_cmp, 0)} {UN}（{spct(U(tp_cmp), 0)}）</b>，各半 {fmt(tp, 0)}（{spct(up)}，{rate}）。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"最新收盤 {fmt(s.px2, 1)}"), ml=270),
          f"目標價是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 2)}{'（可轉債視為換股後）' if _conv else ''}、永續成長 2%。同業比較：每個分部用該組同業中位股價營收比 × 公司歷史相對倍數後加總，除以基本流通股數。兩法落差 {fmt(gap_all, 0)} {UN}／股，其中倍數造成 {fmt(gap_mul, 0)}。", "Val!B6:B10、B98:B99。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 0)}、基準 {fmt(tpS[1], 0)}、保守 {fmt(tpS[2], 0)} {UN}：三個情境差不多，因為情境只在 AI 相關驅動不同，而 AI 對利益影響小。基準終值占企業價值 {pct(tvs, 0)}。",
           table(["項目"] + SC, [["現金流折現（每股，12 個月後）"] + [fmt(v, 0) for v in dcfS], ["同業比較（每股）"] + [fmt(v, 0) for v in cmpS], ["兩法各半"] + [fmt(v, 0) for v in tpS], ["相對最新收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%；情境只在搜尋分流比例、AI 優化預算增幅、聊天介面廣告回收比例、遊戲開發成本節省四項不同。", "Val!B52:D52、B75:D75、B86:B88。各情境內兩法依權重加權，所以「兩法各半」是上兩列的平均。")
t2b = tcard("t2b", "表 2b", "做法換掉，目標價與評等會變多少？",
           f"少數股權的扣法換掉，目標價在 {fmt(min(x[1] for x in alts[:6]), 0)} 到 {fmt(max(x[1] for x in alts[:6]), 0)} {UN} 之間；廣告分部直接用電通現行的 {fmt(ps_dts, 2)} 倍股價營收比，則是 {RT(alt_dts)}。",
           table(["做法", "現金流折現", "同業比較", "兩法各半", "相對最新收盤", "評等"], [[nm, fmt(d, 0), fmt(c, 0), fmt(w, 0), spct(U(w)), rspan(rating(U(w)))] for nm, w, d, c in alts]),
           f"電通和 CyberAgent 一樣把代理的媒體費用全額列入營收，比平台同業更可比；但電通還沒有歷史相對倍數，所以只作對照。CyberAgent 現行股價營收比 {fmt(ps_own, 2)} 倍。", "Val 頁 0.9。")
sec2 = sec("s2", "2　估值") + c2 + t2 + t2b
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>FY2029–FY2033 營業利益率只要 {pct(om_imp, 1)}</b>（模型 {pct(om_mod, 1)}）；或全公司利益率每年下調 {fmt(-opm_need * 100, 1)} 個百分點。公司 FY2027 指引隱含的利益率約 {pct(om_g, 1)}，整本反解（兩法各半）對應約 {pct(om_wb, 1)}。",
           table(["要改的那一項", "模型", "現價成立要"], [["FY2029–33 營業利益率", pct(om_mod, 1), pct(om_imp, 1)], ["全公司營業利益率調整（整本重算）", "0", f"{fmt(opm_need * 100, 2)} 個百分點"]]),
           f"以模型現價 {fmt(px, 1)} {UN}（2026-12-23 收盤）反解。", "RevDCF!B9:B10；Recon!C19。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ── 5 損益 ──
c5 = card("c5", "圖 5", "營業利益與利益率怎麼走？公司指引在哪？",
          f"<b>模型 FY2027 營業利益 {fmt(oi[3], 1)}，公司指引 {fmt(gd['合併營業利益'][1], 1)} {MU}。</b>模型 FY2027 利益率 {pct(om[3], 1)}，與公司指引相近；FY2028 回到 {pct(om[4], 1)}。",
          bar_chart(Y, [{"name": "營業利益（模型基準）", "y": oi}], MU, split=2),
          f"FY2024–FY2026 是實績，之後是基準情境。公司指引只有 FY2027 一年（營業利益 {fmt(gd['合併營業利益'][1], 1)}）。", "PL 第 62、73 列；Recon!D6。")
LAB = [("營收", 110), ("營業成本（COGS）", 112), ("毛利", 113), ("營業費用", 115), ("營業利益", 116), ("其他收入（淨額，含特別損益）", 118), ("稅前利益", 119), ("所得稅", 120), ("稅後淨利（含非控制權益）", 121)]
rows5 = []
Y8 = Y[:8]
for nm, r in LAB:
    A("PL", r, nm[:4])
    rows5.append([nm] + [fmt(v, 1) for v in s.row("表5", nm, "PL", r, COLS[:8], Y8)])
rows5.insert(5, ["　營業利益率"] + [pct(v, 1) for v in s.row("表5", "標準損益表 營業利益率", "PL", A("PL", 117, "營業利益率"), COLS[:8], Y8)])
rows5.append(["每股盈餘（日圓）"] + [fmt(v, 1) for v in s.row("表5", "EPS", "PL", A("PL", 123, "EPS"), COLS[:8], Y8)])
t5 = tcard("t6", "表 5", "標準損益表（日本會計準則；FY2024–FY2026 實績，FY2027 起基準情境）",
           f"營收 FY2026 {fmt(rev[2], 0)} → FY2031 {fmt(rev[7], 0)} {MU}；毛利率約 {pct(N("表5", "FY2026 毛利率", "PL", "E114"), 0)}（廣告代理按毛額認列）。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(Y8)], rows5), "預測年的每股盈餘是稀釋口徑，實績是基本口徑。", "PL!C110:J123。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ── 6 驅動 ──
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"FY2026 網路廣告 {fmt(ad[2], 0)}、遊戲 {fmt(gm[2], 0)}、Media&IP {fmt(med[2], 0)} {MU}。<b>營收最大的是廣告，賺錢最多的是遊戲。</b>",
          bar_chart(Y, [{"name": "網路廣告", "y": ad}, {"name": "遊戲", "y": gm}, {"name": "Media&IP（ABEMA 等）", "y": med}], MU, stacked=True, split=2),
          f"圖上不含投資育成與分部間消除（FY2026 合計 {fmt(rev[2] - ad[2] - gm[2] - med[2], 1)} {MU}）。廣告分部＝無 AI 影響的基礎營收 ＋ AI 增量 ＋ AI 侵蝕。", "PL 第 43、48、49 列（情境 B）。")
sec6 = sec("s6", "6　驅動因子（含營收推導）") + c6
YA = Y[3:]
c7 = card("c7", "圖 7", "AI 對廣告營收是加分還是減分？",
          f"基準情境 FY2033：搜尋分流 {fmt(ai_ero[6], 1)}、聊天介面廣告回收 +{fmt(ai_chat[6], 1)}、優化帶動預算 +{fmt(ai_opt[6], 1)} {MU}。<b>營收是減分，但廣告利益率低，對營業利益只有 {fmt(ai_oi['B'], 2)}</b>（樂觀 +{fmt(ai_oi['A'], 1)}、保守 {fmt(ai_oi['C'], 1)}）。",
          bar_chart(YA, [{"name": "AI 侵蝕（搜尋分流）", "y": ai_ero}, {"name": "聊天介面廣告回收", "y": ai_chat}, {"name": "優化帶動預算", "y": ai_opt}], MU, stacked=True),
          "侵蝕＝搜尋型廣告占比 × 分流到聊天介面的比例；回收＝被分流的廣告中由聊天介面廣告接回的比例。代理商按毛額認列營收，營收變動只有毛利率扣變動費用那一段進營業利益。", "PL 第 45–47 列（情境 B）；Val!B94:D94。")
sec7 = sec("s7", "7　專屬模組：AI 對廣告的增量與侵蝕") + c7
rr = [[f"FY2027 {nm}", fmt(b, 1), fmt(c, 1), spct(d, 1)] for nm, (b, c, d) in gd.items()]
t8 = tcard("t8", "表 8", "模型和公司指引對得上嗎？",
           f"<b>FY2027 大致對得上：營收 {spct(gd['合併營收'][2], 1)}、營業利益 {spct(gd['合併營業利益'][2], 1)}</b>。利益率採公司指引，差距來自模型營收較低。真正的分歧在 FY2028 之後，公司沒有給數字。",
           table(["項目", "模型（基準）", "公司指引", "差距"], rr), "公司指引為 FY2026 決算短信（2026-11-11）的 FY2027 預想，只有合併數字。賣方 FY2027 共識未取得。", "Recon!C5:E8。")
sec8 = sec("s8", "8　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["模型用的現價", f"2026-12-23 收盤 {fmt(px, 1)}（模型評等 {rate_m}，{esc(conf)}）"], ["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 1)}（{spct(up)}，{rate}）"], ["市場共識目標價", "10-22，決算前（逾期）"]],
                      "本頁的上檔與評等用最新收盤；模型與本頁用同一個現價（12-23 收盤），下週換價時一併更新。", "", "Val；Recon。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>利益率回不來</b>：公司說明減益來自長期性支出，或 FY2028 指引的營業利益率仍在 {pct(om_g, 1)} 附近。",
    (f"<b>遊戲失速</b>：FY2027 上半年遊戲營收年增低於約 {pct(gm_flip, 0)}，或唯一新作延期。" if up > 0.25 else f"<b>遊戲比模型好</b>：FY2027 上半年遊戲營收年增高於約 {pct(gm_flip, 0)}，或公司上修 FY2027 營業利益指引，評等會往上。"),
    "<b>遊戲比模型差</b>：唯一新作延期，或 hololive Dreams 上市半年後營收明顯下滑，目標價會往下。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    "<b>減益原因與分部指引</b>：公司與報導都沒有說明，取得後要重設 FY2027 與之後的利益率。",
    "<b>β 與同業</b>：β 兩個來源的日期不同，計算期間沒有核對；電通已有現行倍數，等歷史相對倍數建好再納入同業。",
    "<b>少數股權的組成</b>：有價證券報告書列出 Cygames 的持股與淨資產，但沒有列它的現金，也沒有其他子公司的金額；模型用三年實績的淨利分配比例。Cygames 數字是 2025-09-30，FY2026 版還沒有核對。",
    "<b>已公告未入模型</b>：12 十億日圓自家股回購（2026-11-12 至 2027-01-29）。"], cls="pend")
sec9 = sec("s9", "9　資料狀態") + t9 + inval + pend

tiles = [("最新收盤", fmt(s.px2, 1), UN, s.px2_date), ("加權目標價", fmt(tp, 0), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), UN, f"折現率 {pct(wacc, 2)}"),
         ("同業比較", fmt(tp_cmp, 0), UN, "分部股價營收比加總"), ("FY2027 營業利益指引", fmt(gd['合併營業利益'][1], 1), MU, f"模型 {fmt(gd['合併營業利益'][0], 1)}"), ("遊戲成長的評等分界", pct(gm_flip, 1), "", f"模型用 {pct(gm_base, 1)}")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；最新收盤取自 AI 軟體地圖每週換價的收盤檔（Yahoo Finance 日線）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
build(s, "CyberAgent（4751）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver=next(x["version"] for x in csv.DictReader(open("markets/stock_pages/manifest.csv", encoding="utf-8")) if x["folder"] == "cyberagent"), rec=False)
