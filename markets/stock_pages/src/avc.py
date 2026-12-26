"""奇鋐個股閱讀頁 v1.0（從底層資料重做；重點優先、明細收合）。
資料：company-models avc/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法：python3 avc.py 輸出.html 清單.json"""
import sys
from hwfam import *

m = M("奇鋐", "avc/dist/*奇鋐個股模型_v*.xlsx")
N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
un, px, tp = m.unit, m.px, m.tp
Y59 = [f"FY{y}" for y in range(2025, 2030)]
Y4 = ["2026", "2027", "2028", "2029"]

# ───────── 1 命題 ─────────
m.readings()
gwB = m.blk("表1", "B", "部署 GW")
penA, penB, penC = (m.blk("圖8", s, "液冷滲透率") for s in "ABC")
cont = m.blk("表1", "B", "每 GW 液冷內容")
shr = m.blk("表1", "B", "奇鋐有效份額", nth=1)
lcB = m.summ("圖6", "B", "液冷營收")
lcA = m.summ("圖6", "A", "液冷營收"); lcC = m.summ("圖6", "C", "液冷營收")
epsB_ = m.summ("表1", "B", "EPS")
rev27 = m.summ("表1", "B", "營收")[2]
pe27 = calc("表1", "現價 ÷ 2027 年每股盈餘（基準）", px / epsB_[2], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
tf27 = N("表1", "TrendForce 2027 年液冷滲透率（顆數口徑）", "Recon", f"B{r('Recon', 'CY2027 液冷滲透率')}")
f_gw = calc("圖9", "部署量 2028 ÷ 2026", gwB[2] / gwB[0], "PL 情境 B 部署 GW FY2028 ÷ FY2026")
f_pen = calc("圖9", "液冷滲透率 2028 ÷ 2026", penB[2] / penB[0], "PL 情境 B 液冷滲透率 FY2028 ÷ FY2026")
f_cont = calc("圖9", "每 GW 液冷內容 2028 ÷ 2026", cont[2] / cont[0], "PL 情境 B 每 GW 液冷內容 FY2028 ÷ FY2026")
f_shr = calc("圖9", "奇鋐份額 2028 ÷ 2026", shr[2] / shr[0], "PL 情境 B 奇鋐有效份額 FY2028 ÷ FY2026")
f_lc = calc("圖9", "液冷營收 2028 ÷ 2026", lcB[3] / lcB[1], "PL 情境 B 液冷營收 FY2028 ÷ FY2026")
assert abs(f_gw * f_pen * f_cont * f_shr / f_lc - 1) < 0.005, f_gw * f_pen * f_cont * f_shr / f_lc

flip = m.flips
flip_txt = "；".join(f"{nm}是 {fmt(v, 0)} {un}（{spct(U(v))}，{rt}）" for nm, v, rt in flip)
c1 = card("c1", "圖 1", "把量換低、把估值設定換掉，評等會變嗎？",
          f"<b>{m.vol_sentence()}</b>" + (f"測過的讀法裡會改變評等的：{flip_txt}。" if flip else "圖上其他讀法也都不改變評等。"),
          m.body1, m.how1, m.src1)
props = [["部署量（產業每年新增的 AI 電力）", f"2026 年 {fmt(gwB[0], 1)} GW → 2028 年 {fmt(gwB[2], 1)} GW（{fmt(f_gw, 2)} 倍）", "讀自上游 Siliconomics；資料中心層的讀數較低（圖 7）"],
         ["液冷滲透率", f"2026 年 {pct(penB[0], 0)} → 2027 年 {pct(penB[1], 0)} → 2028 年 {pct(penB[2], 0)}", f"假設值。公司 11-10 法說：2027 年底前 GPU 與 ASIC 運算晶片專案 100% 採水冷 [Interested-party]，高於模型 2028 年的 {pct(penB[2], 0)}；TrendForce 2027 年是 {pct(tf27, 0)}（按顆數算，口徑不同）。這組數字與雙鴻共用，這次先不改；代價是基準 2027 年營收只有 {fmt(rev27, 0)} {m.munit}，低於 10、11 月營收年化的約 277 {m.munit}，等於假設明年零成長"],
         ["每 GW 液冷內容", f"2026 年 {fmt(cont[0], 0)} → 2027 年 {fmt(cont[1], 0)} → 2028 年 {fmt(cont[2], 0)} 百萬美元", "新一代機架每 GW 的機架數較少，模型另加內容調整（假設）後大致持平"],
         ["奇鋐份額", f"2026 年 {pct(shr[0], 1)} → 2028 年 {pct(shr[2], 1)}", "2026 年由券商說的液冷占營收比重反推（公司未揭露），之後每年下滑是假設"],
         ["估值", f"現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍", f"同業比較法按十年歷史倍數乘上 {fmt(m.rm, 2)}（表 3）"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題：液冷滲透率與每架液冷內容的上升，能不能抵銷新一代機架每 GW 機架數下降與份額流失。基準情境的答案是<b>液冷營收 2026 → 2028 年變成 {fmt(f_lc, 2)} 倍</b>，靠的是部署量與滲透率（圖 9）。",
           table(["命題的一項", "基準情境怎麼設", "依據與疑點"], props, num_from=9),
           "滲透率、內容調整、份額相對值在模型裡都標為假設。", "PL 情境 B 推導區塊；Recon 研調對照列；Val 相對倍數調整。")
sec1 = sec("s1", "1　命題與核心問題", "模型的命題：奇鋐的 AI 營收＝產業部署 GW ×（液冷滲透率 × 每 GW 液冷內容 × 奇鋐份額 ＋ 每 GW 的 AI 氣冷與機構營收）。會計年度＝日曆年；金額為新台幣。") + c1 + t1

sec2 = m.sec_val()
sec3 = m.sec_sens(eps_note="液冷滲透率的低、高兩個設定都讓每股盈餘下降：模型的案例連 2026 年的滲透率一起改，由營收反推的份額跟著變（見模型敏感度表的設定欄）。")
sec4 = m.sec_rev()

# ───────── 5 損益 ─────────
he_dummy = None
epsA, epsB, epsC = (m.summ("圖5", s, "EPS") for s in "ABC")
g27 = calc("圖5", "基準每股盈餘 2027 年增", epsB[2] / epsB[1] - 1, "PL 摘要 EPS FY2027 ÷ FY2026 − 1")
g28 = calc("圖5", "基準每股盈餘 2028 年增", epsB[3] / epsB[2] - 1, "PL 摘要 EPS FY2028 ÷ FY2027 − 1")
g29 = calc("圖5", "基準每股盈餘 2029 年增", epsB[4] / epsB[3] - 1, "PL 摘要 EPS FY2029 ÷ FY2028 − 1")
eps_take = (f"基準情境：2025 年 {fmt(epsB[0], 1)} → 2026 年 {fmt(epsB[1], 1)} → 2027 年 {fmt(epsB[2], 1)}（{spct(g27, 0)}）→ 2028 年 <b>{fmt(epsB[3], 1)} {un}</b>（{spct(g28, 0)}），2029 年幾乎持平（{spct(g29, 0)}）。"
            f"2028 年樂觀 {fmt(epsA[3], 1)}、保守 {fmt(epsC[3], 1)} {un}。")
sec5 = m.sec_pl(eps_take)

# ───────── 6 驅動因子 ─────────
SEG = [("液冷", "液冷營收"), ("AI 氣冷與機構", "AI 氣冷與機構營收"), ("一般伺服器與網通", "一般伺服器與網通營收"), ("非伺服器", "非伺服器營收")]
segB = [(nm, m.summ("圖6", "B", lab)) for nm, lab in SEG]
revB = m.summ("圖6", "B", "營收")
lcsh = m.summ("圖6", "B", "液冷 ÷ 營收")
inc = calc("圖6", "營收增加 2026→2028（基準）", revB[3] - revB[1], "PL 摘要 營收 FY2028 − FY2026")
inc_lc = calc("圖6", "其中液冷增加", lcB[3] - lcB[1], "PL 摘要 液冷營收 FY2028 − FY2026")
inc_sh = calc("圖6", "液冷占營收增加的比重", inc_lc / inc, "液冷增加 ÷ 營收增加")
seg_rows = [[nm] + [fmt(v, 1) for v in ys] for nm, ys in segB] + [["營收合計"] + [fmt(v, 1) for v in revB], ["液冷 ÷ 營收"] + [pct(v, 0) for v in lcsh]]
c6 = card("c6", "圖 6", "營收由哪幾塊組成？成長來自哪一塊？",
          f"基準情境營收 2026 年 {fmt(revB[1], 0)} → 2028 年 {fmt(revB[3], 0)} {m.munit}，增加 {fmt(inc, 0)}，其中<b>液冷增加 {fmt(inc_lc, 0)}（占 {pct(inc_sh, 0)}）</b>。液冷占營收由 2025 年 {pct(lcsh[0], 0)} 升到 2028 年 {pct(lcsh[3], 0)}。",
          bar_chart(Y59, [{"name": nm, "y": ys} for nm, ys in segB], m.munit, stacked=True, split=1) + fold(table([m.munit] + Y59, seg_rows), "展開分部營收表"),
          "2025 年營收合計是實績，分部拆分含模型推導；2026 年含已公布各季與第四季估計。液冷營收＝部署量 × 液冷滲透率 × 每 GW 液冷內容 × 匯率 × 奇鋐份額；AI 氣冷與機構＝部署量 × 每 GW 營收 × 相對值；其餘兩塊＝2026 年拆分 × 成長率（假設）。",
          "PL 情境 B 摘要的分部營收列。")
c7 = m.gw_card("c7", "圖 7")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + c7

# ───────── 7 專屬模組：液冷 ─────────
assert penA[0] == penB[0] == penC[0]
c8 = card("c8", "圖 8", "液冷滲透率：三個情境差多少？",
          f"2028 年：樂觀 {pct(penA[2], 0)}、<b>基準 {pct(penB[2], 0)}</b>、保守 {pct(penC[2], 0)}；2026 年三情境同為 {pct(penB[0], 0)}。這一項是假設值；公司只說過 2027 年底前新專案 100% 採水冷，沒有揭露全年平均。",
          line_chart(Y4, [{"name": "樂觀", "y": [v * 100 for v in penA], "color": C[1], "dash": True, "label_pts": [1, 3]}, {"name": "基準", "y": [v * 100 for v in penB], "color": C[0], "label_pts": [0, 1, 2, 3]},
                          {"name": "保守", "y": [v * 100 for v in penC], "color": C[2], "dash": True, "label_pts": [1, 3]}], "%（按部署 GW 計）", ymin=0),
          f"滲透率＝當年新部署的 AI 電力中採用液冷的比重（按 GW 計）。研調 TrendForce 的 2027 年數字是 {pct(tf27, 0)}（按顆數計，口徑不同，不能直接相比）。", "PL 三情境推導區塊的液冷滲透率列；Recon 研調對照列。")
fac = [("部署量（GW）", f_gw), ("液冷滲透率", f_pen), ("每 GW 液冷內容", f_cont), ("奇鋐份額", f_shr), ("＝液冷營收", f_lc)]
c9 = card("c9", "圖 9", "液冷營收 2026 → 2028 年變成幾倍？靠哪一項？",
          f"基準情境液冷營收 {fmt(lcB[1], 0)} → {fmt(lcB[3], 0)} {m.munit}，是 <b>{fmt(f_lc, 2)} 倍</b>：部署量 {fmt(f_gw, 2)} 倍 × 滲透率 {fmt(f_pen, 2)} 倍 × 每 GW 內容 {fmt(f_cont, 2)} 倍 × 份額 {fmt(f_shr, 2)} 倍。<b>成長來自部署量與滲透率；每 GW 內容持平，份額是減項。</b>",
          hbar_chart(fac, "倍（2028 年 ÷ 2026 年）", colors=[C[0], C[0], C[0], C[0], "#444"], ref=(1.0, "1 倍＝不變"), ml=200),
          "四項相乘＝液冷營收的倍數（匯率假設不變）。部署量讀自上游；其餘三項是模型假設。", "PL 情境 B 推導區塊：部署 GW、液冷滲透率、每 GW 液冷內容、奇鋐有效份額、液冷營收。")
c10 = card("c10", "圖 10", "液冷營收：三個情境差多少？",
           f"2028 年液冷營收：樂觀 {fmt(lcA[3], 0)}、<b>基準 {fmt(lcB[3], 0)}</b>、保守 {fmt(lcC[3], 0)} {m.munit}；樂觀是基準的 {fmt(calc('圖10', '液冷營收 樂觀 ÷ 基準（2028）', lcA[3] / lcB[3], 'PL 摘要 液冷營收 FY2028 情境 A ÷ 情境 B'), 2)} 倍。2027 年三情境只差在滲透率，2028 年起再加上部署量的差別。",
           line_chart(Y59, [{"name": "樂觀", "y": lcA, "color": C[1], "dash": True, "label_pts": [3, 4]}, {"name": "基準", "y": lcB, "color": C[0], "label_pts": [0, 1, 2, 3, 4]},
                            {"name": "保守", "y": lcC, "color": C[2], "dash": True, "label_pts": [3, 4]}], m.munit, split=1),
           "三個情境的差別：液冷滲透率（2027 年起）與產業部署量（2028 年起；見圖 7）。", "PL 三情境摘要的液冷營收列；README 情境對應。")
sec7 = sec("s7", "7　奇鋐專屬：液冷滲透率、每 GW 內容與份額") + c8 + c9 + c10

# ───────── 8 對帳 ─────────
j = r("Recon", "FY2028 EPS vs")
gs28 = N("表7", "2028 年每股盈餘 高盛", "Recon", f"B{j}"); d28 = N("表7", "2028 年每股盈餘差距（基準對高盛）", "Recon", f"F{j}"); d28A = N("表7", "2028 年每股盈餘差距（樂觀對高盛）", "Recon", f"D{j}")
j2 = r("Recon", "FY2027 液冷 ÷ 營收 vs")
kg = N("表7", "凱基 2027 年液冷占營收（超過）", "Recon", f"B{j2}"); mlc = N("表7", "模型基準 2027 年液冷占營收", "Recon", f"E{j2}")
cf = N("表7", "市場共識未來 12 個月每股盈餘", "In", f"E{r('In', 'cons_feps', exact=True)}")
nx = N("表7", "現價日起算 12 個月落在 2027 年的比重", "In", f"E{r('In', 'ntm_x', exact=True)}")
nb = calc("表7", "模型未來 12 個月每股盈餘（基準）", (1 - nx) * epsB[1] + nx * epsB[2], "PL 摘要 EPS FY2026、FY2027 依天數加權（In 頁 ntm_x）")
extra = [["未來 12 個月每股盈餘（基準）對 市場共識", f"{fmt(nb, 1)} {un}", f"{fmt(cf, 1)} {un}", f"模型{'低' if nb < cf else '高'} {pct(abs(calc('表7', '模型 ÷ 共識 − 1（未來 12 個月）', nb / cf - 1, '模型未來 12 個月每股盈餘 ÷ In 頁 cons_feps − 1')), 0)}；共識是 10-01、第三季財報前的數字"],
         ["2027 年液冷占營收（基準）對 凱基", pct(mlc, 0), f"超過 {pct(kg, 0)}", "模型較低"]]
sec8 = m.sec_recon(extra_rows=extra)

# ───────── 9 資料狀態 ─────────
inval = m.std_inval() + [f"<b>營運面</b>：液冷滲透率、每架液冷內容、份額三項任何一項明顯偏離假設。模型測過的單項裡，對 2028 年每股盈餘影響最大的是{m.te[0][0]}。",
                         "<b>每季可觀察</b>：公司法說的液冷占營收比重、伺服器與網通比重、毛利率；新一代機架的液冷內容與冷板供應商份額。"]
limits = ["2026 年液冷占營收只有券商說法（30–35%），公司沒有揭露；份額是由這個數字反推的。",
          "液冷滲透率、每架內容調整、份額相對值都是假設，也是對 2028 年每股盈餘影響較大的幾項（圖 4）。",
          "部署量用新一代 GPU 機架的每 GW 資本支出換算；自研晶片機架每 GW 資本支出較低，GW 可能低估。",
          f"模型列的限制：十年本益比資料含 2016–2022 年 AI 之前的低倍數。歷史倍數折扣 {fmt(m.rm, 2)} 用的也是十年資料，可能有同樣偏低的問題（這一句是推論）。",
          "稅前利益與 2025 年各季營收為推導值。"]
pend = m.std_pend()
pend.insert(1, f"<b>歷史倍數折扣要不要用。</b>折扣 {fmt(m.rm, 2)} 讓同業比較法由 {fmt(m.tp_craw, 0)} 變成 {fmt(m.tp_cadj, 0)} {un}；不用的話加權目標價 {fmt(m.norm, 0)} {un}（{spct(U(m.norm))}），評等是{rating(U(m.norm))}。{'圖 1b 測過的讀法裡只有這一項會改變評等。' if rating(U(m.norm)) != m.rate else '評等不變，但這是圖 1b 裡讓目標價變動最大的一項。'}預設：照模型規則保留，在頁上標明。")
sec9 = m.sec_data(inval, pend, limits)

# ───────── 橫幅、重點 ─────────
both = "一高一低" if (m.tp_dcf - px) * (m.tp_cadj - px) < 0 else "同方向"
banner = (f"<p>奇鋐現價 {fmt(px, 0)} 元（{m.px_date}），模型加權目標價 <b>{fmt(tp, 0)} 元（{spct(m.up)}）</b>，{m.rate}。現金流折現 {fmt(m.tp_dcf, 0)}、同業比較 {fmt(m.tp_cadj, 0)}，{both}。"
          f"把量換成資料中心層較低的讀數是 {fmt(m.tp_alt, 0)} 元，{'仍' if m.rate_alt == m.rate else '變成'}{m.rate_alt}。{'測過的讀法裡，會改變評等的是同業比較要不要按歷史倍數打折' if rating(U(m.norm)) != m.rate else '目標價變動最大的是同業比較不按歷史倍數打折'}：不打折，加權目標價是 {fmt(m.norm, 0)} 元（{spct(U(m.norm))}，{rating(U(m.norm))}）。" + (lambda c: "會改變評等的讀法是" + "、".join(f"{re.sub('^(營運單項|估值設定)：', '', a)}：{fmt(v, 0)} 元（{spct(U(v))}，{r_}）" for a, v, r_ in c) + f"；目標價再低 {pct(1 - m.dn_b[1] / tp, 1)} 就變{m.dn_b[0]}。" if c else "")([x for x in m.flips if x[1] != m.norm]) + "</p>")
e27 = m.e27
obs = [f"<b>評等：{m.rate}。</b>加權目標價 {fmt(tp, 0)} 元，比現價{'低' if m.up < 0 else '高'} {pct(abs(m.up), 1)}。{m.boundary_sentence()}",
       f"<b>量換低，評等不變。</b>改用資料中心層讀數，目標價 {fmt(m.tp_alt, 0)} 元（{spct(m.alt_d)}），比現價低 {pct(abs(m.up_alt), 1)}，仍在中立範圍。" if m.rate_alt == m.rate else f"<b>量換低，評等會變。</b>{m.vol_sentence()}",
       f"<b>{'評等的關鍵是歷史倍數折扣。' if rating(U(m.norm)) != m.rate else '目標價最敏感的是歷史倍數折扣。'}</b>同業前瞻本益比中位數 {fmt(m.pe_peer, 1)} 倍，模型按十年歷史乘上 {fmt(m.rm, 2)}；不乘，加權目標價 {fmt(m.norm, 0)} 元、{rating(U(m.norm))}。",
       f"<b>成長靠液冷。</b>基準情境液冷營收 2026 → 2028 年是 {fmt(f_lc, 2)} 倍，來自部署量（{fmt(f_gw, 2)} 倍）與滲透率（{fmt(f_pen, 2)} 倍）；份額是減項（{fmt(f_shr, 2)} 倍）。滲透率與份額是模型假設：公司給過 2027 年底的滲透率說法（新專案 100% 水冷），沒有給份額。",
       f"<b>模型比券商保守。</b>2027 年每股盈餘基準 {fmt(epsB[2], 1)} 元，相對 {len(e27)} 個券商來源是 {spct(min(d for _, _, d in e27), 0)}～{spct(max(d for _, _, d in e27), 0)}；2028 年基準 {fmt(epsB[3], 1)} 元，比高盛 {fmt(gs28, 1)} 元低 {pct(abs(d28), 0)}。券商數字是 8–10 月的。"]
sec1, banner, obs = m.core(sec1, banner, obs, f"液冷的成長是真的，但價格已經反映大半。目標價最敏感的是估值倍數：同業本益比照十年歷史乘 {fmt(m.rm, 2)}，把同業比較由 {fmt(m.tp_craw, 0)} 壓到 {fmt(m.tp_cadj, 0)} 元；不壓的話上檔是 {spct(U(m.norm))}" + ("，離買進的 +25% 只差一點。" if 0 <= 0.25 - U(m.norm) < 0.05 else f"，{rating(U(m.norm))}。"), "液冷滲透率是否如公司所說在 2027 年底到 100%、奇鋐份額（公司不揭露，是模型假設）、每季液冷營收占比；券商是否續上修 2028 年獲利。", "情境差在產業部署量、液冷滲透率與奇鋐份額。")
m.finish("奇鋐（3017）個股閱讀頁", "金額：新台幣", banner, m.std_tiles(), obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, sys.argv)
