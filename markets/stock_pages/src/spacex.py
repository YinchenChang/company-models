"""SpaceX（含 xAI）個股閱讀頁 v1.0（從底層資料重做）。
資料：company-models spacex/dist 的個股模型活頁簿（計算程式輸出）、markets/prices/closes_latest.csv。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 spacex.py 輸出.html 清單.json"""
from bk import *

P = "SpaceX"
k = K(P, "spacex/dist/*SpaceX個股模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
UN, MU = "美元", "十億美元"
SC = ["樂觀", "基準", "保守"]

# ───────── 基本數字 ─────────
jp = r("Val", "現價（")
px = N("橫幅", "現價（模型用）", "Val", f"B{jp}")
px_date = re.search(r"(\d{4}-\d\d-\d\d)", S("橫幅", "現價日", "Val", f"A{jp}")).group(1)
px2, px2_date = latest_px(P, "SPCX")
SAMEPX = px2_date == px_date and abs(px2 - px) < 1e-6   # 模型已接每週換價（2026-12-18 起）：現價就是最新收盤
tp = N("橫幅", "加權目標價", "Val", f"B{r('Val', '目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("橫幅", "現金流折現目標價", "Val", f"B{r('Val', 'DCF 目標價（情境加權）')}")
tp_sotp = N("橫幅", "分部加總目標價", "Val", f"B{r('Val', 'Comparable 目標價')}")
tp_cons = N("橫幅", "市場共識目標價", "Val", f"B{r('Val', '市場共識目標價')}")
U = lambda v: v / px - 1
up = calc("橫幅", "上檔（對模型用現價）", U(tp), "加權目標價 ÷ 現價 − 1")
up2 = calc("橫幅", "上檔（對最新收盤）", tp / px2 - 1, "加權目標價 ÷ 最新收盤 − 1")
rate = rating(up); rate2 = rating(up2)
assert rate == S("橫幅", "模型投資建議", "Val", f"B{r('Val', '投資建議', exact=True)}")
ver = re.search(r"v\d+(?:\.\d+)+", S("橫幅", "模型版本", "README", "A1")).group(0)
jt = r("Val", "情境目標價（A／B／C")
tpS = row("表2", "情境目標價", "Val", jt, "BCD", SC)
dcfS = row("表2", "現金流折現每股（12 個月後）", "Val", r("Val", "DCF 情境價值推到 12 個月後"), "BCD", SC)
sotpS = row("表2", "分部加總每股", "Val", r("Val", "分部加總每股價值（主值"), "BCD", SC)
wS = [N("表2", f"情境權重 {s}", "In", f"E{r('In', 'tp_w' + c, exact=True)}") for s, c in zip(SC, "ABC")]
w_dcf = N("表2", "現金流折現權重", "In", f"E{r('In', 'w_dcf', exact=True)}")
wacc = N("表2", "折現率", "Val", f"B{r('Val', 'WACC（')}")
gate = row("圖9", "五年自由現金流（收支關卡口徑）", "CF", r("CF", "收支關卡：自由現金流"), "BCD", SC)
gate_co = row("圖9", "五年自由現金流（公司口徑）", "CF", r("CF", "對照：公司口徑 FCF"), "BCD", SC)
debt5 = row("圖9", "五年新增舉債", "CF", r("CF", "其中：五年新增舉債"), "BCD", SC)
tp_r1 = N("圖1", "自用 AI 只計成本的目標價", "Val", f"B{r('Val', '讀法 1（自用 AI 只計成本）')}")

# Sens：案例表（D＝加權目標價、E＝相對基準、H＝收支關卡 B）
def sens(label, fig="圖1"):
    j = r("Sens", label)
    return N(fig, f"敏感度：{label} 的加權目標價", "Sens", f"D{j}"), j

c_pace_lo, _ = sens("SI 名目算力新增速度（只動 pace，不動 Q4）：低")
c_half, jh = sens("融資受限：FY2027 起建置速度減半")
c_mgmt, jm = sens("管理層路徑：2027 年底 13 GW")
c_kflat, _ = sens("k 不收斂（三情境 k 維持已簽合約起始值 k0）：高")
c_g2, _ = sens("G2 校準：k0 使 2027Q1 合併營收＝35")
c_g2flat, _ = sens("G2 校準＋k 不收斂")
c_q3, _ = sens("起始倍數改用 2026Q3 實績"); c_4th, _ = sens("第四份代管合約視為重複"); c_all23, _ = sens("三情境 FY2030 k 都維持新約上緣"); c_B23, _ = sens("情境 B 的 FY2030 k：高")
k_q3 = N("圖8", "2026 年第三季實績倍數", "Recon", f"C{r('Recon', '對照：基準起始 k0')}")
c_hold_hi, _ = sens("Tokenomics IF_HoldEcon 四世代同時：高")
c_hold_lo, _ = sens("Tokenomics IF_HoldEcon 四世代同時：低")
c_w_lo, _ = sens("WACC：低"); c_w_hi, _ = sens("WACC：高")
gate_half = N("圖1", "建置減半的五年自由現金流（基準）", "Sens", f"H{jh}"); gate_mgmt = N("圖1", "管理層路徑的五年自由現金流（基準）", "Sens", f"H{jm}")
cases = [("模型目標價（三情境加權）", tp), ("量：算力新增速度低案", c_pace_lo), ("量：融資受限，2027 年起建置速度減半", c_half), ("量：管理層路徑（2027 年底 13 GW）", c_mgmt),
         ("租金：三情境 2030 年都守住新約上緣 2.3 倍", c_all23), ("租金：一直維持已簽合約水準", c_kflat), ("租金：起點照 2027 年第一季營收指引校準、仍下降", c_g2), ("租金：照指引校準且倍數不下降", c_g2flat), ("自用算力只計成本、不計價值", tp_r1)]
c_up = [calc("圖1", f"{nm} 上檔", U(v), "目標價 ÷ 現價 − 1") for nm, v in cases]
c_rate = [rating(u) for u in c_up]
flips = [(nm, v, u, rt) for (nm, v), u, rt in zip(cases[1:], c_up[1:], c_rate[1:]) if rt != rate]
assert all(c_rate[i] == rate for i in (1, 2, 3))
c_up2 = [calc("圖1", f"{nm} 上檔（對最新收盤）", v / px2 - 1, "目標價 ÷ 最新收盤 − 1") for nm, v in cases]
c_rate2 = [rating(u) for u in c_up2]
flips2 = [nm for (nm, v), rt in zip(cases[1:], c_rate2[1:]) if rt != rate2]

# ───────── 1 命題 ─────────
YC = "CGHIJK"; YL = ["2025", "2026", "2027", "2028", "2029", "2030"]   # FY2025A、FY2026E…FY2030E
B0 = r("PL", "情境 B（")
jrev = r("PL", "合併營收", exact=True, after=B0)
revB = row("表5", "合併營收（基準）", "PL", jrev, YC, YL)
gwB = row("圖7", "期末 SI 名目算力", "Thesis", r("Thesis", "期末 SI 名目算力"), "GHIJK", YL[1:])
gw_q3 = N("圖7", "2026-09-30 SI 名目算力", "Thesis", f"E{r('Thesis', '期末 SI 名目算力')}")
kA, kB, kC = (row("圖8", f"租金 ÷ 持有成本（{s}）", "Seg", r("Seg", "k＝每 GW 年營收 ÷ 持有成本", nth=i), "FHIJK", ["2026Q4", "2027", "2028", "2029", "2030"]) for i, s in enumerate(SC))
siB = row("圖6", "SI 分部營收（基準）", "PL", r("PL", "SI (Super Intelligence", after=B0), YC, YL)
cnB = row("圖6", "Connectivity 營收（基準）", "PL", r("PL", "Connectivity", exact=True, after=B0), YC, YL)
spB = row("圖6", "Space 營收（基準）", "PL", r("PL", "Space", exact=True, after=B0), YC, YL)
extB = row("圖6", "SI 對外雲端服務營收（基準）", "PL", r("PL", "SI 對外雲端服務", after=B0), "GHIJK", YL[1:])
invB = row("圖9", "SI 投資合計", "Thesis", r("Thesis", "SI 投資合計"), "GHIJK", YL[1:])
fcfB = row("圖9", "自由現金流（收支關卡口徑，基準）", "CF", r("CF", "自由現金流（收支關卡口徑", after=r("CF", "情境 B（")), "GHIJK", YL[1:])
newdB = row("圖9", "新增舉債（基準）", "CF", r("CF", "新增舉債", after=r("CF", "情境 B（")), "GHIJK", YL[1:])
debtB = row("圖9", "期末債務本金（基準）", "CF", r("CF", "期末債務本金", after=r("CF", "情境 B（")), "HIJK", YL[2:])
si_sh28 = calc("表1", "SI 占營收 2028（基準）", siB[3] / revB[3], "PL SI 分部營收 ÷ 合併營收")

intro = ("模型的命題：SpaceX 合併了 xAI。xAI（財報的 SI 分部）大舉投資算力，一部分出租給外部客戶、一部分自用（訓練 Grok 等）；Starlink（Connectivity 分部）是現金來源。"
         "三個問題：算力投資能不能由租金回本；Starlink 的現金與上市募得的資金能撐多久；把新增折舊與收購獎酬算進去後，每股值多少。會計年度＝日曆年；金額為美元。")
flip_txt = "；".join(f"{nm}是 {fmt(v, 1)} {UN}（{spct(u)}，{rt}）" for nm, v, u, rt in flips)
assert max(tpS) < px < c_g2flat
k_px = N("圖1", "現價成立所需的租金倍數（不下降、維持同一值）", "Recon", f"B{r('Recon', 'k 不收斂：三情境 k')}"); k_g2 = N("圖1", "2027 年第一季營收指引反解的租金倍數", "Recon", f"D{r('Recon', '對照：基準起始 k0')}")
ways0 = [("保守情境", tpS[2]), ("基準情境", tpS[1]), ("樂觀情境", tpS[0]), ("模型目標價（三情境加權）", tp), ("一直維持已簽合約的租金", c_kflat), ("租金照公司營收指引校準、且倍數不下降", c_g2flat)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現價要成立，得相信什麼？",
          f"<b>得相信 xAI 今天簽到的算力租金能一直收下去。</b>用公司已簽合約的月費算，租金是持有成本的 {fmt(kB[0], 2)} 倍；長期維持 {fmt(k_px, 2)} 倍，目標價就等於現價 {fmt(px, 0)} {UN}，差距只有 {pct(k_px / kB[0] - 1, 0)}。一直維持已簽合約水準的目標價是 {fmt(c_kflat, 0)} {UN}（{spct(U(c_kflat))}，{rating(U(c_kflat))}）。<b>模型不這樣假設：</b>這些合約 2027 年起任一方 90 天通知就能終止，模型讓倍數降到 2030 年的 {fmt(kB[4], 2)}，三個情境是 {fmt(tpS[2], 1)}／{fmt(tpS[1], 1)}／{fmt(tpS[0], 1)} {UN}（保守／基準／樂觀），所以是{rate}。看空的全部理由就是這個下降。",
          hbar_chart(ways0, UN, colors=[RCOL[rating(U(v))] for _, v in ways0], ref=(px, f"現價 {fmt(px, 0)}"), ml=330),
          f"情境目標價＝該情境的現金流折現與分部加總加權。「租金」兩列是模型換掉租金假設後整本重算的加權目標價。長條顏色＝該數字對模型用現價（{px_date} 收盤 {fmt(px, 2)} {UN}）的評等" + ("（模型已接每週換價，就是最新收盤）。" if SAMEPX else f"；最新收盤是 {fmt(px2, 2)}。") + f"公司營收指引是公司自己的說法（有利害關係），模型只列為敏感度案例。",
          "Val 情境目標價列、結論各列；Sens 租金案例；Seg 租金 ÷ 持有成本列；Recon 第 6 節 k 各列。")
c1 = card("c1", "圖 1b", "把量換掉、把租金假設換掉，評等會變嗎？",
          f"<b>量怎麼換都不變：建得慢（新增速度低案 {fmt(c_pace_lo, 1)}、建置減半 {fmt(c_half, 1)} {UN}）或照管理層說的建得快（{fmt(c_mgmt, 1)} {UN}），都是{rate}。</b>"
          f"會改變評等的是租金假設：{flip_txt}。" + ("" if SAMEPX else f"<b>但模型現價已過期</b>：用最新收盤 {fmt(px2, 2)} {UN}算，會過線的只剩" + ("、".join(flips2) if flips2 else "（沒有）") + f"（放空門檻由 {fmt(px * 0.5, 1)} 變成 {fmt(px2 * 0.5, 1)} {UN}）。"),
          hbar_chart(cases, UN, colors=[RCOL[x] for x in c_rate], ref=(px, f"現價 {fmt(px, 2)}"), ml=300)
          + fold(table(["讀法", f"目標價（{UN}）", f"相對現價 {fmt(px, 2)}", "照評等規則"], [[esc(nm), fmt(v, 1), spct(u), rspan(rt)] for (nm, v), u, rt in zip(cases, c_up, c_rate)]) if SAMEPX else
                 table(["讀法", f"目標價（{UN}）", f"相對模型現價 {fmt(px, 2)}", "照評等規則", f"相對最新收盤 {fmt(px2, 2)}", "照評等規則"], [[esc(nm), fmt(v, 1), spct(u), rspan(rt), spct(u2), rspan(rt2)] for (nm, v), u, rt, u2, rt2 in zip(cases, c_up, c_rate, c_up2, c_rate2)]), "展開各讀法的目標價與評等"),
          f"每一列都是模型換掉該項輸入後整本重算的結果（長條顏色＝該讀法的評等；相對 {px_date} 收盤 {fmt(px, 2)} {UN}）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。"
          f"「租金相對成本的倍數」＝對外出租每 GW 年營收 ÷ 每 GW 年持有成本（持有成本讀自 Tokenomics，已含折舊與資金成本）；模型假設這個倍數由已簽合約的 {fmt(kB[0], 2)} 倍逐年下降（圖 8）。"
          f"建得快目標價較高、但錢更不夠：管理層路徑下基準情境五年自由現金流 {fmt(gate_mgmt, 0)} {MU}（模型基準 {fmt(gate[1], 0)}；建置減半 {fmt(gate_half, 0)}）。",
          "Val 結論各列；Sens 案例表 D、H 欄。")
props = [["xAI 的算力（量）", f"⁠2026 年底 {fmt(gwB[0], 2)} GW → 2027 年底 {fmt(gwB[1], 1)} → 2028 年底 {fmt(gwB[2], 1)} → 2030 年底 {fmt(gwB[4], 1)} GW", "2026 年底用公司指引中值；之後按第四季投資速度年化（假設）。三情境共用同一條量的路徑"],
         ["租金相對成本的倍數", f"⁠2026 年第四季 {fmt(kB[0], 2)} → 2028 年 {fmt(kB[2], 2)} → 2030 年 {fmt(kB[4], 2)}", f"起點＝公司三份已簽合約的月費 ÷ 年底對外算力（前版用 2026 年第三季實績 {fmt(k_q3, 2)}）；2030 年基準值借用 Alphabet，不是 SpaceX 自己的續約資料（1.0～2.3）；樂觀到 {fmt(kA[4], 2)}、保守到 {fmt(kC[4], 2)}"],
         ["合併營收", f"⁠2026 年 {fmt(revB[1], 0)} → 2027 年 {fmt(revB[2], 0)} → 2028 年 {fmt(revB[3], 0)} {MU}", f"⁠2028 年 xAI 分部占 {pct(si_sh28, 0)}"],
         ["資金", f"⁠2026–2030 年自由現金流合計 {fmt(gate[1], 0)} {MU}，新增舉債 {fmt(debt5[1], 0)} {MU}", "收支關卡口徑（扣融資租賃本金與以融資取得的設備）"],
         ["自用算力", "假設自用算力創造的價值剛好等於它的資金成本（不賺不賠）", f"判斷題；若只計成本不計價值，目標價 {fmt(tp_r1, 1)} {UN}"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題：xAI 每 GW 算力的租金，比持有成本高多少、能維持多久。<b>基準情境假設這個倍數由 {fmt(kB[0], 2)} 降到 2030 年的 {fmt(kB[4], 2)}</b>；三個情境的差別主要就在這條路徑與 Starlink 的訂戶增長。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9), "標「假設」的項目在模型裡沒有公司揭露或第三方數字可對。", "Thesis、Seg、PL、CF 的情境 B 各列。")
sec1 = sec("s1", "1　命題與核心問題", intro) + c0 + c1 + t1

# ───────── 2 估值 ─────────
ratio = calc("圖2", "共識 ÷ 模型目標價", tp_cons / tp, "市場共識目標價 ÷ 加權目標價")
four = [("現金流折現（DCF）", tp_dcf), ("分部加總", tp_sotp), ("兩法各半（主要目標價）", tp), ("市場共識", tp_cons)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"模型的兩個方法都遠低於現價 {fmt(px, 2)} {UN}：現金流折現 {fmt(tp_dcf, 1)}、分部加總 {fmt(tp_sotp, 1)}，各半得 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>。市場共識目標價 {fmt(tp_cons, 0)} {UN}是模型的 {fmt(ratio, 1)} 倍。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 2)}"), ml=260),
          f"目標價是 12 個月後（2027-12-23）的價值；分部加總乘目標日往後 12 個月的獲利與營收，和現金流折現同一時點。現金流折現：折現率 {pct(wacc, 1)}，明確期到 2032 年。分部加總：Starlink 與其他業務用同業倍數，xAI 對外出租用它自己的現金流折現。權重各 {pct(w_dcf, 0)} 是假設。共識只作對照，日期見模型。", "Val 結論各列；In 權重。")
rel = [calc("表2", f"情境目標價相對現價 {s}", U(v), "情境目標價 ÷ 現價 − 1") for s, v in zip(SC, tpS)]
tvs = row("表2", "終值占企業價值", "Val", r("Val", "DCF 終值占 EV"), "BCD", SC)
t2 = tcard("t2", "表 2", "三個情境各值多少？",
           f"樂觀 {fmt(tpS[0], 1)} {UN}（{spct(rel[0], 0)}）、<b>基準 {fmt(tpS[1], 1)} {UN}（{spct(rel[1], 0)}）</b>、保守 {fmt(tpS[2], 1)} {UN}（{spct(rel[2], 0)}）；連樂觀情境都低於現價。",
           table(["項目"] + SC, [[f"情境目標價（{UN}）"] + [fmt(v, 1) for v in tpS], ["相對現價"] + [spct(v, 0) for v in rel], [f"　現金流折現（{UN}）"] + [fmt(v, 1) for v in dcfS], [f"　分部加總（{UN}）"] + [fmt(v, 1) for v in sotpS],
                                    ["情境權重"] + [pct(v, 0) for v in wS], ["五年自由現金流（" + MU + "）"] + [fmt(v, 0) for v in gate], ["現金流折現：終值占企業價值"] + [pct(v, 0) for v in tvs]]),
           "情境目標價＝該情境的現金流折現與分部加總各半。終值占比超過 100% 表示明確期（到 2032 年）的現金流現值合計是負的，價值全靠 2032 年以後。", "Val 結論與 DCF 彙總、分部加總各列；CF 收支關卡。")
sec2 = sec("s2", "2　估值") + c2 + t2

# ───────── 3 敏感度 ─────────
j0 = r("Sens", "輸入（白話）")
tv = []
for j in sorted(k.idx["Sens"]):
    if j > j0 and isinstance(k.idx["Sens"][j].get("A"), str):
        a = k.idx["Sens"][j]["A"].strip()
        lo = N("圖3", f"{a} 低", "Sens", f"B{j}") if isinstance(k.raw("Sens", f"B{j}"), float) else None
        hi = N("圖3", f"{a} 高", "Sens", f"C{j}") if isinstance(k.raw("Sens", f"C{j}"), float) else None
        if lo is not None or hi is not None:
            nm = re.sub(r"（.*", "", a)
            nm = {"G2 校準後 k 不收斂": "照營收指引校準且租金倍數不下降", "k 不收斂": "租金倍數不下降", "情境 B 的 FY2030 k": "基準情境 2030 年的租金倍數", "起始倍數改用 2026Q3 實績": "租金起點改回 2026 年第三季實績", "情境 A 的 FY2030 k": "樂觀情境 2030 年的租金倍數", "三情境 FY2030 k 都維持新約上緣": "三情境 2030 年租金都守住 2.3 倍", "G2 校準：k0 使 2027Q1 合併營收＝35": "租金起點照 2027 年第一季營收指引校準", "k 收斂年數": "租金倍數下降的年數",
                  "Tokenomics 四個 GPU 世代的每 MW 年持有成本同時取低／高": "四個晶片世代的持有成本同時取低／高", "Tokenomics 一致低／高成本": "持有成本、營運費用與投資成本一致取低／高"}.get(nm, nm)
            tv.append((nm, lo, hi))
tv.sort(key=lambda x: -max(abs(x[1] or 0), abs(x[2] or 0)))
big = tv[0]
tv_show = [x for x in tv if max(abs(x[1] or 0), abs(x[2] or 0)) < 2][:8]
need = calc("圖3", "升到放空所需的目標價變動", px * 0.5 / tp - 1, "現價 × 0.5 ÷ 加權目標價 − 1")
f2 = lambda x: "／".join(spct(v) for v in x[1:] if v is not None)
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？",
          f"最大的一項不在圖上：<b>{big[0]}，目標價是基準的 {fmt(1 + big[2], 1)} 倍</b>（圖 1b）。其餘各項裡最大的是 {tv_show[0][0]}（{f2(tv_show[0])}）、{tv_show[1][0]}（{f2(tv_show[1])}）、{tv_show[2][0]}（{f2(tv_show[2])}）。目標價要多 {pct(need, 0)} 才會由{rate}升到放空。",
          tornado(tv_show),
          f"一次只改一項、其餘不動，整本重算；共 {len(tv)} 項，圖上是扣掉最大一項後影響最大的 8 項。括號內依序是輸入取低值／取高值的結果，不代表目標價的低與高。模型沒有另列對每股盈餘的敏感度表。", "Sens「加權目標價相對基準」表。")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3

# ───────── 4 反向 DCF ─────────
R = lambda lab, c="B": f"{c}{r('RevDCF', lab)}"
ev_x = N("表4", "企業價值需放大倍數", "RevDCF", R("EV 需放大為模型的倍數"))
im = N("表4", "現價隱含營業利益率", "RevDCF", R("現價隱含的營業利益率")); mm = N("表4", "模型等效營業利益率", "RevDCF", R("模型：基準的等效營業利益率"))
ir = N("表4", "現價隱含營收倍數", "RevDCF", R("現價隱含的營收倍數"))
r28i = N("表4", "現價隱含 2028 營收", "RevDCF", R("現價隱含的 FY2028 營收（")); r28m = N("表4", "模型 2028 營收", "RevDCF", R("模型：FY2028 營收（"))
iw = N("表4", "現價隱含折現率", "RevDCF", R("現價隱含的 WACC"))
jm_ = r("RevDCF", "隱含 EV ÷ NTM 調整後 EBITDA")
mi = N("表4", "現價隱含分部加總倍數", "RevDCF", f"B{jm_}"); mmod = N("表4", "模型分部加總倍數", "RevDCF", f"C{jm_}")
assert im > 1
t4 = card("t4", "表 4", "股價要成立，什麼必須是真的？",
          f"現價隱含的企業價值是基準情境現金流折現的 <b>{fmt(ev_x, 1)} 倍</b>。只動一項：營業利益率要超過 100%（做不到）；或 ⁠2028–2032 年營收與營業利益都是模型的 <b>{fmt(ir, 1)} 倍</b>（2028 年營收 {fmt(r28i, 0)} 對模型 {fmt(r28m, 0)} {MU}）；或折現率只有 {pct(iw, 1)}（模型 {pct(wacc, 1)}；模型判讀這幾乎等於永續成長率，不具經濟意義）。",
          table(["一次只動一項", "模型基準", "現價隱含"], [["⁠2028–2032 年營業利益率（等效）", pct(mm, 1), pct(im, 0) + "（做不到）"], ["⁠2028–2032 年營收與營業利益的倍數", "1 倍", f"{fmt(ir, 1)} 倍"], ["折現率", pct(wacc, 1), pct(iw, 1)],
                                             ["分部加總：企業價值 ÷ 未來 12 個月調整後 EBITDA", f"{fmt(mmod, 1)} 倍", f"{fmt(mi, 1)} 倍"]]),
          "前三列把基準情境的現金流折現倒推到等於現價，一次只動一項。最後一列只看分部加總那一半：整體倍數要到多少，分部加總才等於現價。", "RevDCF 各列；Val 折現率。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
def plrow(fig, nm, lab, exact=False):
    return row(fig, nm + "（基準）", "PL", r("PL", lab, exact=exact, after=B0), YC, YL)
ebitda = plrow("表5", "調整後 EBITDA", "合併調整後 EBITDA"); aidep = plrow("表5", "新增 AI 折舊", "其中：新增 AI 折舊"); opi = plrow("表5", "合併營業利益", "合併營業利益", True)
ni = plrow("表5", "淨利", "淨利", True); eps = plrow("表5", "每股盈餘（GAAP 稀釋）", "EPS（GAAP 稀釋")
A0, C0 = r("PL", "情境 A（"), r("PL", "情境 C（")
epsA = row("圖5", "每股盈餘（樂觀）", "PL", r("PL", "EPS（GAAP 稀釋", after=A0), "GHIJK", YL[1:]); epsC = row("圖5", "每股盈餘（保守）", "PL", r("PL", "EPS（GAAP 稀釋", after=C0), "GHIJK", YL[1:])
opm = [calc("表5", f"營業利益率 {y}（基準）", a / b, "PL 合併營業利益 ÷ 合併營收") for y, a, b in zip(YL, opi, revB)]
pe27 = calc("圖5", "現價 ÷ 2027 年每股盈餘（基準）", px / eps[2], "現價 ÷ PL EPS FY2027")
SI = r("PL", "項目", after=r("PL", "口徑：GAAP（財報口徑營業利益"), exact=True) - 0
YS = "CDEFGHIJ"; YSL = ["2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"]
assert [k.raw("PL", f"{c}{SI}") for c in YS] == ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
sir = lambda nm, lab, exact=False: row("表5", nm, "PL", r("PL", lab, after=SI, exact=exact), YS, YSL)
s_rev = sir("營收（標準損益表）", "營收", True); s_cogs = sir("營業成本", "營業成本"); s_gp = sir("毛利", "毛利", True); s_opx = sir("營業費用", "營業費用（")
s_opi = sir("營業利益（標準損益表）", "營業利益", True); s_oth = sir("其他收入淨額（含利息收支）", "其他收入"); s_ni = sir("稅後淨利", "稅後淨利"); s_eps = sir("每股盈餘（標準損益表）", "EPS（GAAP 稀釋")
assert all(abs(a - b) < 1e-6 for a, b in zip(s_rev[2:], revB)) and all(abs(a - b) < 1e-6 for a, b in zip(s_eps[3:], eps[1:]))
s_opm = [calc("表5", f"營業利益率 {y}（標準損益表）", a / b, "營業利益 ÷ 營收") for y, a, b in zip(YSL, s_opi, s_rev)]
c5 = card("c5", "圖 5", "每股盈餘往哪裡走？",
          f"基準情境：2026 年 {fmt(eps[1], 2)} → 2027 年 {fmt(eps[2], 2)} → 2028 年 <b>{fmt(eps[3], 2)} {UN}</b> → 2030 年 {fmt(eps[5], 2)}；2028 年以後不再成長（2029 年 {fmt(eps[4], 2)}）。2029 年營業利益仍在增加（2028 年 {fmt(s_opi[5], 1)} → 2029 年 {fmt(s_opi[6], 1)} {MU}），但其他收入淨額（主要是利息）由 {fmt(s_oth[5], 1)} 變為 {fmt(s_oth[6], 1)} {MU}，把增加的部分抵掉（2030 年的下滑本頁沒有拆解）；新增 AI 折舊也由 2027 年 {fmt(aidep[2], 0)} 增到 2030 年 {fmt(aidep[5], 0)} {MU}。現價是 2027 年每股盈餘的 {fmt(pe27, 0)} 倍。",
          line_chart(YL[1:], [{"name": "樂觀", "y": epsA, "color": C[1], "dash": True, "label_pts": [2, 4]}, {"name": "基準", "y": eps[1:], "color": C[0], "label_pts": [0, 1, 2, 3, 4]}, {"name": "保守", "y": epsC, "color": C[2], "dash": True, "label_pts": [2, 4]}], f"{UN}／股"),
          "美國一般公認會計原則（GAAP）稀釋每股盈餘。2026 年＝前三季實績＋第四季模型估計；2027 年起是模型預估。2025 年以前是上市前的股本，每股盈餘不可直接相比，圖上不畫。", "PL 三情境的 EPS（GAAP 稀釋）列。")
t5 = tcard("t6", "表 5", "簡明損益表（GAAP；2023–2025 年實績，2026 年含前三季實績，2027–2030 年基準情境預估）",
           f"營收 2025 年 {fmt(revB[0], 1)} → 2026 年 {fmt(revB[1], 1)} → 2027 年 {fmt(revB[2], 0)} → 2028 年 {fmt(revB[3], 0)} {MU}；營業利益率 2027 年 {pct(opm[2], 1)}、2028 年 {pct(opm[3], 1)}、2030 年 {pct(opm[5], 1)}。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(YSL)], [["營收"] + [F(v, 1) for v in s_rev], ["營業成本"] + [F(v, 1) for v in s_cogs], ["毛利"] + [F(v, 1) for v in s_gp], ["營業費用"] + [F(v, 1) for v in s_opx],
                  ["營業利益"] + [F(v, 1) for v in s_opi], ["　營業利益率"] + [pct(v, 1) for v in s_opm], ["其他收入淨額（含利息收支）"] + [F(v, 1) for v in s_oth], ["稅後淨利"] + [F(v, 1) for v in s_ni], [f"每股盈餘（{UN}）"] + [F(v, 2) for v in s_eps]]),
           "取自模型的標準損益表（情境 B）。預測年的營業成本與營業費用是模型由分部調整後 EBITDA 往下推導的拆分，不是逐項預估。2023–2025 年是上市前的股本，每股盈餘不能和 2026 年以後直接相比（模型註明）。", f"PL 標準損益表（第 {SI}–{SI + 15} 列）。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
d_si = calc("圖6", "SI 營收增加 2026→2028", siB[3] - siB[1], "PL SI 分部營收 FY2028 − FY2026"); d_all = calc("圖6", "合併營收增加 2026→2028", revB[3] - revB[1], "PL 合併營收 FY2028 − FY2026")
ext_sh = calc("圖6", "對外雲端服務占 SI 營收 2028", extB[2] / siB[3], "PL SI 對外雲端服務 ÷ SI 分部營收")
c6 = card("c6", "圖 6", "營收由哪幾塊組成？變動來自哪一塊？",
          f"基準情境營收 2026 年 {fmt(revB[1], 0)} → 2028 年 {fmt(revB[3], 0)} {MU}（增加 {fmt(d_all, 0)}），其中 <b>xAI 分部增加 {fmt(d_si, 0)}</b>。2028 年 xAI 分部 {fmt(siB[3], 0)} {MU}裡，對外出租算力占 {pct(ext_sh, 0)}。",
          bar_chart(YL, [{"name": "xAI（SI 分部）", "y": siB, "color": C[0]}, {"name": "Starlink（Connectivity）", "y": cnB, "color": C[1]}, {"name": "發射（Space）", "y": spB, "color": C[2]}], MU, stacked=True, split=1)
          + fold(table([MU] + YL, [["xAI（SI 分部）"] + [F(v, 1) for v in siB], ["　其中：對外出租算力"] + ["—"] + [F(v, 1) for v in extB], ["Starlink（Connectivity）"] + [F(v, 1) for v in cnB], ["發射（Space）"] + [F(v, 1) for v in spB], ["合併營收"] + [F(v, 1) for v in revB]]), "展開分部營收表"),
          "分部是公司財報的三個分部。對外出租營收＝對外出租的平均在役 GW × 每 GW 年營收（＝租金倍數 × 持有成本）；出租與自用的比例由單一客戶資料推估（假設）。Starlink＝訂戶 × 每戶月費，加企業與政府。2026 年＝前三季實績＋第四季估計。", "PL 情境 B 分部營收列。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6

# ───────── 7 專屬：量、租金、資金 ─────────
JC = r("Coord", "WIF_PlayerGW_YE_xai_2026", exact=True)
w26 = N("圖7", "資料中心層讀數：xAI 2026 年底", "Coord", f"C{JC}")
w_ver = re.search(r"v\d+\.\d+\.\d+", S("圖7", "資料中心層快照版本", "Coord", f"A{r('Coord', 'Wattonomics v')}")).group(0)
gap26 = calc("圖7", "模型 ÷ 資料中心層 − 1（2026 年底）", gwB[0] / w26 - 1, "Thesis 期末 SI 名目算力 FY2026 ÷ Coord 資料中心層讀數 − 1")
c7 = card("c7", "圖 7", "「量」：xAI 的算力建得多快？",
          f"模型：2026 年 9 月底 {fmt(gw_q3, 1)} GW → 年底 {fmt(gwB[0], 2)} → 2027 年底 {fmt(gwB[1], 1)} → 2028 年底 <b>{fmt(gwB[2], 1)} GW</b> → 2030 年底 {fmt(gwB[4], 1)} GW。資料中心層對 2026 年底的讀數是 {fmt(w26, 2)} GW，模型高 {pct(gap26, 0)}（模型協調頁註明這個層級值與個股模型同源，不是獨立對照）；2027 年以後資料中心層沒有 xAI 單獨的讀數可對。",
          bar_chart(YL[1:], [{"name": "年底名目算力", "y": gwB, "color": C[0]}], "GW"),
          f"量是 xAI 自己的名目算力（IT 口徑），不讀上游的產業總量。2026 年底＝公司指引中值；2027、2028 年按 2026 年第四季的投資速度年化；2029 年起新增量逐年收斂。三情境共用這條路徑。資料中心層讀數取自模型協調頁記載的 Wattonomics {w_ver} 快照值（模型不讀入）。量的高低對目標價的影響見圖 1b：建得快目標價較高、資金缺口也較大。", "Thesis 期末 SI 名目算力；Coord 資料中心層快照列。")
c8 = card("c8", "圖 8", "租金相對成本的倍數：三個情境怎麼走？",
          f"2026 年第四季三情境都是 {fmt(kB[0], 2)} 倍（公司已簽合約的月費；2026 年第三季實績是 {fmt(k_q3, 2)}）；到 2030 年樂觀 {fmt(kA[4], 2)}、<b>基準 {fmt(kB[4], 2)}</b>、保守 {fmt(kC[4], 2)} 倍（保守＝租金只夠付持有成本）。這條路徑是全模型最承重的假設：基準的終點借用 Alphabet，SpaceX 沒有揭露任何續約價；12 月現貨降價約三成是方向上的佐證，但降後的 10～12 美元仍與 Google 合約（換算每顆每小時約 11.5 美元）相當，還看不到租金跌近成本。三情境都守住 2.3 倍是 {fmt(c_all23, 1)} {UN}（{rating(U(c_all23))}）；倍數完全不下降，目標價是 {fmt(c_kflat, 1)} {UN}：" + (f"對現價 {spct(c_up[5])}（{c_rate[5]}）。" if SAMEPX else f"對模型現價 {spct(c_up[5])}（{c_rate[5]}），對最新收盤 {spct(c_up2[5])}（{c_rate2[5]}）。"),
          line_chart(["2026Q4", "2027", "2028", "2029", "2030"], [{"name": "樂觀", "y": kA, "color": C[1], "dash": True, "label_pts": [4]}, {"name": "基準", "y": kB, "color": C[0], "label_pts": [0, 2, 4]}, {"name": "保守", "y": kC, "color": C[2], "dash": True, "label_pts": [4]}], "倍", ymin=0.8),
          f"倍數＝對外出租每 GW 年營收 ÷ 在役機隊每 GW 年持有成本（Tokenomics 口徑，已含折舊與資金成本）；1 倍＝剛好打平。起點＝Anthropic 每月 31 億、Google 每月 9.2 億、第四份（對手方未具名、單一二手來源）每月 11.1 億美元，年化後除以 2026 年底對外算力；不計第四份時目標價 {fmt(c_4th, 1)}，改回第三季實績是 {fmt(c_q3, 1)}。之後逐年線性走到各情境 2030 年的設定值（假設）。", "Seg 三情境的 k 列。")
c9 = card("c9", "圖 9", "錢夠不夠？每年要再借多少？",
          f"不夠。基準情境 2026–2030 年自由現金流合計 <b>{fmt(gate[1], 0)} {MU}</b>（樂觀 {fmt(gate[0], 0)}、保守 {fmt(gate[2], 0)}），2027–2029 年新增舉債 {fmt(newdB[1], 0)}／{fmt(newdB[2], 0)}／{fmt(newdB[3], 0)} {MU}，2029 年底債務本金 {fmt(debtB[2], 0)} {MU}。xAI 一年的投資（2027 年 {fmt(invB[1], 0)}）就超過全公司當年營收（{fmt(revB[2], 0)}）。",
          bar_chart(YL[1:], [{"name": "自由現金流（收支關卡口徑）", "y": fcfB, "color": C[7]}, {"name": "新增舉債", "y": newdB, "color": C[3]}], MU),
          f"收支關卡口徑＝營運現金 − 現金資本支出 − 融資租賃本金 − 以融資取得的設備；公司口徑（只扣現金資本支出）五年合計是 {fmt(gate_co[1], 0)} {MU}。新增舉債＝現金低於模型設定的最低現金時補足。三個情境都需要舉債。照本專案的收支關卡規則（不在這本模型內），收支不過的個股不列買進。", "CF 收支關卡與情境 B 各列；Thesis SI 投資合計。")
sec7 = sec("s7", "7　SpaceX 專屬：量、租金、資金") + c7 + c8 + c9

# ───────── 8 對帳 ─────────
jg = r("Recon", "2027Q1 合併營收指引")
g_q1 = N("表6", "2027 年第一季營收指引中值", "Recon", f"B{jg}"); m_q1 = N("表6", "模型 2027 年第一季營收", "Recon", f"C{r('Recon', '本模型 2027Q1 合併營收')}")
gapq = calc("表6", "模型 ÷ 指引中值 − 1", m_q1 / g_q1 - 1, "Recon 本模型 2027Q1 合併營收 ÷ 指引中值 − 1")
inband = S("表6", "是否落在指引區間", "Recon", f"B{r('Recon', '是否落在指引區間')}")
t6 = tcard("t8", "表 6", "模型和公司指引、和資料中心層對得起來嗎？",
           f"<b>營收對不上公司指引：</b>2027 年第一季營收，模型 {fmt(m_q1, 1)} 對公司指引中值 {fmt(g_q1, 0)} {MU}（模型低 {pct(-gapq, 0)}；模型判讀：{esc(inband)}）。照指引校準租金起點，目標價 {fmt(c_g2, 1)} {UN}，仍是{c_rate[6]}；再加上倍數不下降才會到 {fmt(c_g2flat, 0)} {UN}。量：2026 年底模型 {fmt(gwB[0], 2)} GW 對資料中心層 {fmt(w26, 2)} GW。",
           table(["對照項目", "本模型", "對照值", "說明"], [["2027 年第一季合併營收（" + MU + "）", fmt(m_q1, 1), fmt(g_q1, 0), "公司法說指引中值；模型只拿來檢查、沒有硬套"], ["2026 年底 xAI 名目算力（GW）", fmt(gwB[0], 2), fmt(w26, 2), f"資料中心層（Wattonomics {w_ver}）讀數；模型用公司指引中值"],
                                                    [f"加權目標價（{UN}）", fmt(tp, 1), fmt(tp_cons, 0), "市場共識目標價；只作對照"]], num_from=9),
           "公司指引是公司自己的說法（有利害關係）。模型選擇不把營收指引套進基準，而是列為檢查與敏感度案例；這是模型的判斷，是否改採指引校準尚未決定（見第 9 節）。", "Recon 第 5 節；Coord 資料中心層快照列；Sens 案例表。")
sec8 = sec("s8", "8　對帳") + t6

# ───────── 9 資料狀態 ─────────
nchk, bad = k.checks()
state = S("表7", "模型狀態", "Sens", f"D{r('Sens', '模型狀態')}")
bad_txt = "全部為 0" if not bad else f"{len(bad)} 格不為 0：" + "；".join(f"{sh}!{c}（{a[:28]}…）＝{fmt(v, 2)}" for sh, c, a, v in bad[:3])
t7 = tcard("t9", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}，狀態 {state}；{fmt(nchk, 0)} 格核對值{bad_txt}。" + (f"股價是 {px_date} 收盤 {fmt(px, 2)} {UN}，模型已接上每週換價（2026-12-18 起），同業股價也一起換。" if SAMEPX else f"<b>股價是舊的：</b>模型用 {px_date} 收盤 {fmt(px, 2)} {UN}，{px2_date} 收盤是 {fmt(px2, 2)} {UN}；用新股價算，上檔是 {spct(up2)}，仍是{rate2}。"),
           table(["項目", "狀態"], [["模型版本與狀態", f"{ver}｜{state}"], ["核對格", f"{fmt(nchk, 0)} 格；{bad_txt}"], ["模型用的現價", f"{px_date} 收盤 {fmt(px, 2)} {UN}" + ("（每週換價）" if SAMEPX else "")]] + ([] if SAMEPX else [["最新收盤", f"{px2_date} {fmt(px2, 2)} {UN}（上檔 {spct(up2)}，{rate2}）"]])),
           "核對格＝模型各頁以「檢查／核對」開頭的列（不含標明應為 1 的權重合計）。", "各頁核對列；Sens 模型狀態；Val 現價；markets/prices/closes_latest.csv。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    (f"<b>往上（放空）</b>：加權目標價要到 {fmt(px * 0.5, 1)} {UN}，比現在多 {pct(need, 0)}。圖 1b 列出的讀法裡會過線的：" + ("、".join(nm for nm, _, _, _ in flips) or "（沒有）") + "。") if SAMEPX else
    (f"<b>往上（放空）</b>：加權目標價要到 {fmt(px * 0.5, 1)} {UN}（對最新收盤是 {fmt(px2 * 0.5, 1)}），比現在多 {pct(need, 0)}。圖 1b 列出的讀法裡，對模型現價會過線的：" + "、".join(nm for nm, _, _, _ in flips) + "；對最新收盤只剩" + ("、".join(flips2) if flips2 else "（沒有）") + "。"),
    f"<b>合約</b>：Anthropic、Google 在 2027 年第一、二季是否行使 90 天終止權、續約價多少；續約價守住就推翻模型。12 月媒體引述 SemiAnalysis：Anthropic 不續約約 5 萬顆 H200，SpaceX 把小型 Blackwell 叢集現貨由每顆每小時約 15 美元降到 10～12 美元；兩家公司都沒有證實。",
    f"<b>租金</b>：xAI 對外出租每 GW 年營收相對持有成本的倍數，是否由 {fmt(kB[0], 2)} 倍往下走。每季可由 SI 分部營收 ÷ 平均在役算力觀察。",
    "<b>營收指引</b>：公司 2027 年第一季營收是否達到指引；若達到，推論是租金起點或上線 GW 至少一項高於模型（模型對帳頁：兩者任一放大都可補足）。",
    "<b>資金</b>：新債的利率與額度、是否再發股；建置速度是否因資金受限而放慢。",
    "<b>每季可觀察</b>：季報的分部營收與調整後 EBITDA、資本支出、名目算力、Starlink 訂戶數。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", ([] if SAMEPX else [
    f"<b>現價過期。</b>模型用 {px_date} 收盤 {fmt(px, 2)} {UN}，最新（{px2_date}）{fmt(px2, 2)} {UN}；評等不變。預設：下次換價時更新。"]) + [
    f"<b>租金起點要不要照公司營收指引校準。</b>照指引校準，目標價 {fmt(c_g2, 1)} {UN}（{c_rate[6]}）；模型現在只列為檢查。預設：維持，等 2027 年第一季實績。",
    f"<b>自用算力的價值。</b>基準假設不賺不賠；只計成本是 {fmt(tp_r1, 1)} {UN}。這是判斷題，尚未決定。預設：維持。",
    f"<b>量的對照。</b>模型的資料中心層讀數是 Wattonomics {w_ver} 的舊快照。Wattonomics v0.4.0 的新 GW 已出來（2026-12-16），但這個模型還沒重讀，協調頁仍是舊快照；待模型更新時對準。"], cls="pend")
limits = box("模型的已知限制", [
    "公司 2026 年才上市；2023–2025 年實績是上市前的股本，每股盈餘不能與之後直接相比。",
    "租金倍數的下降路徑、出租與自用的比例、自用算力的價值都是假設。",
    f"持有成本、每 GW 投資讀自 Tokenomics；持有成本取低值或高值（低少 {pct(1 - c_hold_lo / tp, 0)}、高多 {pct(c_hold_hi / tp - 1, 0)}）對目標價的影響很大（敏感度表）。",
    "Starlink 與其他業務的同業倍數是判斷；與特斯拉的合併案不在模型內。",
    "市場共識目標價與部分共識數字日期較舊，只作對照。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

p_sell = calc("觀察", "離開強力放空所需的機率（租金一直不降）", (px * 0.5 - tp) / (c_kflat - tp), "（現價 × 50% − 目標價）÷（租金不降的目標價 − 目標價）")
p_neu = calc("觀察", "到中立所需的機率（租金一直不降）", (px * 0.75 - tp) / (c_kflat - tp), "（現價 × 75% − 目標價）÷（租金不降的目標價 − 目標價）")
# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p>SpaceX 現價 {fmt(px, 2)} {UN}（{px_date}" + ("" if SAMEPX else f"；最新 {fmt(px2, 2)}") + f"），模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。現金流折現 {fmt(tp_dcf, 1)}、分部加總 {fmt(tp_sotp, 1)}，連樂觀情境 {fmt(tpS[0], 1)} 都低於現價。"
          f"五年自由現金流 {fmt(gate[1], 0)} {MU}，要舉債。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 1)} {UN}，比現價低 {pct(-up, 1)}" + ("" if SAMEPX else f"；用最新股價 {fmt(px2, 2)} {UN}算是 {spct(up2)}，也是{rate2}") + f"。連樂觀情境 {fmt(tpS[0], 1)} 都低於現價。",
       f"<b>為什麼看空：模型假設算力租金會往成本靠攏。</b>租金由已簽合約的 {fmt(kB[0], 2)} 倍成本降到 2030 年 {fmt(kB[4], 2)}（借用 Alphabet）。最強反證：一直維持已簽水準是 {fmt(c_kflat, 0)} {UN}（{c_rate[5]}），維持 {fmt(k_px, 2)} 倍就等於現價。相信租金不降的機率要到約 {pct(p_sell, 0)} 才離開強力放空、約 {pct(p_neu, 0)} 才到中立。",
       f"<b>量換了，評等不變。</b>算力建得慢（{fmt(c_pace_lo, 1)}、{fmt(c_half, 1)} {UN}）或建得快（{fmt(c_mgmt, 1)} {UN}）都是{rate}；建得快資金缺口更大（五年 {fmt(gate_mgmt, 0)} {MU}）。",
       f"<b>錢不夠。</b>基準情境 2026–2030 年自由現金流合計 {fmt(gate[1], 0)} {MU}，2027 年起舉債；三個情境都需要舉債。股價要成立，2028–2032 年營收與營業利益要是模型的 {fmt(ir, 1)} 倍。",
       "<b>最需要觀察：</b>xAI 分部每季營收對算力投資的比例（租金有沒有往成本靠）；2027 年第一季營收對公司指引；Starlink 訂戶與現金流；新增舉債的金額。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("現價（模型用）", fmt(px, 2), UN, f"{px_date} 收盤" + ("（每週換價）" if SAMEPX else f"；最新 {fmt(px2, 2)}")), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 1), UN, spct(calc("橫幅", "現金流折現相對現價", U(tp_dcf), "現金流折現目標價 ÷ 現價 − 1"), 0)),
         ("分部加總", fmt(tp_sotp, 1), UN, spct(calc("橫幅", "分部加總相對現價", U(tp_sotp), "分部加總目標價 ÷ 現價 − 1"), 0)), ("五年自由現金流", fmt(gate[1], 0), MU, "基準情境 2026–2030 年"), ("變成放空的目標價", fmt(px * 0.5, 1), UN, f"還差 {pct(need, 0)}")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v2.2（從底層資料重做；12-24 修正租金起點、情境與目標日；12-16 檢查：這個模型還沒改讀 Wattonomics v0.4.0，頁上數字未反映下修；12-18 起現價接上每週換價）｜模型 {ver}｜現價日 {px_date}｜金額：美元"
foot = (f"資料：{k.wb.rel}（個股模型計算程式的輸出）、markets/prices/closes_latest.csv。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("SpaceX（SPCX，含 xAI）個股閱讀頁", sub, rate, banner, tiles, obs, navs, body, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
