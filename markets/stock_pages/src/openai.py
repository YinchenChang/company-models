"""OpenAI 個股閱讀頁 v1.0（從底層資料重做）。OpenAI 未上市：模型是收支模型，沒有目標價與評等。
資料：company-models OpenAI 收支模型活頁簿（計算程式輸出）。
不讀任何舊 HTML、html.json、版面程式。用法（在 company-models 根目錄）：python3 openai.py 輸出.html 清單.json"""
import os, re
from bk import *

P = "OpenAI"
k = K(P, "openai/dist/*OpenAI收支模型_v*.xlsx")
N, S, r, calc, row = k.N, k.S, k.r, k.calc, k.row
MU = "十億美元"
RATE = "未上市"
RCOL[RATE] = "#5f6368"
RB = lambda sh, lab, **kw: r(sh, lab, col="B", **kw)
YC = "DEFGHI"; YL = ["2025", "2026", "2027", "2028", "2029", "2030"]
def ser(fig, nm, sh, lab, **kw):
    return row(fig, nm, sh, RB(sh, lab, **kw), YC, YL)
sm = lambda xs: sum(x for x in xs if x is not None)
ver = re.search(r"v\d+\.\d+\.\d+", S("橫幅", "模型版本", "README", "A1")).group(0)

# ───────── 年度序列 ─────────
rev = ser("圖1", "營收淨額（扣 Microsoft 分成）", "Funding", "營收淨額（截頂後")
comp = ser("圖1", "算力成本（現金口徑）", "Funding", "算力成本（現金口徑）")
nonc = ser("圖1", "非算力成本（不含股權報酬）", "Funding", "非算力成本（不含股權報酬）")
sbc = ser("圖1", "股權報酬", "Funding", "股權報酬（非現金")
gap = ser("圖1", "差額（營收 − 全成本）", "Funding", "差額（含股權報酬")
fcf = ser("圖8", "自由現金流", "Funding", "自由現金流＝差額")
full = ser("圖1", "全成本（含股權報酬）", "Cost", "全成本（含股權報酬；現金口徑）")
cov = ser("圖2", "覆蓋率（營收 ÷ 全成本）", "Cost", "覆蓋率＝營收 ÷ 全成本")
u_rev = ser("圖2", "每 VR 等值 GW 營收", "Cost", "每 VR 等值 GW：營收")
u_cost = ser("圖2", "每 VR 等值 GW 全成本", "Cost", "每 VR 等值 GW：全成本（含股權報酬）")
u_comp = ser("圖2", "每 VR 等值 GW 算力成本", "Cost", "每 VR 等值 GW：算力成本（現金）")
gap_e = ser("圖3", "經濟口徑差額", "Cost", "經濟口徑：差額（含股權報酬）")
gross = ser("圖6", "營收總額", "Revenue", "總額（訂閱＋API＋廣告＋其他）")
r_sub = ser("圖6", "訂閱營收", "Revenue", "訂閱合計"); r_api = ser("圖6", "API 營收", "Revenue", "API 營收", exact=True); r_ad = ser("圖6", "廣告營收", "Revenue", "廣告營收")
r_seat = ser("圖6", "企業席位訂閱", "Revenue", "企業席位 訂閱營收")
ms = ser("圖6", "Microsoft 分成", "Revenue", "Microsoft 分成", exact=True)
ent = ser("圖6", "企業端占比", "Revenue", "企業端占（消費端＋企業端）")
tgt = ser("表4", "管理層營收目標", "Reverse", "管理層營收目標")
need_gw = ser("圖7", "總需求 GW", "Compute", "總需求 GW＝"); rd_gw = ser("圖7", "研發 GW", "Compute", "研發 GW"); inf_gw = ser("圖7", "推論 GW（截頂後）", "Compute", "推論 GW（截頂後）", exact=True)
sup_gw = ser("圖7", "供給 GW 合計", "Compute", "供給 GW 合計"); idle_gw = ser("圖7", "閒置 GW", "Compute", "閒置 GW")
s_ms = ser("圖7", "供給：Microsoft Azure", "Compute", "供給 GW：Microsoft Azure"); s_or = ser("圖7", "供給：Oracle", "Compute", "供給 GW：Oracle")
c_rd = ser("圖7", "研發算力成本", "Cost", "研發算力", exact=True); c_inf = ser("圖7", "推論算力成本", "Cost", "推論算力", exact=True)
q3 = ser("圖7", "研發占全部營運成本", "Cost", "Q3＝研發合計")
pay = ser("圖7", "合約實付合計", "Cost", "合約實付合計"); own = ser("圖7", "自有資本支出", "Cost", "自有資本支出（扣合作方出資）")
p_or = ser("圖7", "合約實付：Oracle", "Cost", "合約實付：Oracle"); p_ms = ser("圖7", "合約實付：Microsoft Azure", "Cost", "合約實付：Microsoft Azure")
ext = ser("圖8", "當年外部資金需求", "Funding", "當年外部資金需求（來源順序")
cum = ser("圖8", "累計外部資金需求", "Funding", "累計外部資金需求", exact=True)
cum_amz = ser("圖3", "累計外部資金需求（計入 Amazon 條件式）", "Funding", "累計外部資金需求（情境）")
cum_rev = ser("圖3", "累計外部資金需求（管理層目標達成）", "Reverse", "累計外部資金需求（反向）")
fcf_rev = ser("圖3", "自由現金流（管理層目標達成）", "Reverse", "自由現金流（反向）")
cash = ser("圖8", "年底現金", "Funding", "年底現金", exact=True)
raised = N("圖8", "2026 年已到位融資合計", "Funding", f"E{RB('Funding', '已到位融資合計')}")
amz = N("圖3", "Amazon 條件式流入", "Funding", f"E{RB('Funding', 'Amazon 條件式流入（情境）')}")
cont = N("圖8", "或有負債合計", "Funding", f"D{RB('Funding', '或有負債合計')}"); offbs = N("圖8", "表外承諾存量", "Funding", f"D{RB('Funding', '對照：表外承諾存量')}")
RV = lambda fig, nm, lab, c="I": N(fig, nm, "Reverse", f"{c}{RB('Reverse', lab)}")
m_api = RV("表4", "只靠 API 的所需倍數 2030", "只靠 API：API 營收所需倍數"); m_sub = RV("表4", "只靠訂閱的所需倍數 2030", "只靠訂閱：訂閱營收所需倍數"); m_both = RV("表4", "兩線等比例的所需倍數 2030", "兩線等比例")
pu = RV("表4", "模型 2030 付費用戶（百萬）", "正向付費用戶"); pu_need = RV("表4", "只靠訂閱所需付費用戶（百萬）", "只靠訂閱：所需付費用戶"); wau = RV("表4", "2030 週用戶數計畫（百萬）", "對照：2030 週用戶數計畫")
b_ad = RV("表4", "橋接：廣告提高到內部路徑", "＋廣告由正向提高至內部路徑"); b_user = RV("表4", "橋接：用戶提高至計畫", "＋用戶提高至計畫"); b_res = RV("表4", "橋接：核心殘差", "＋核心殘差")
old_tgt = RV("表4", "舊版 2030 目標", "對照：舊版 2030 目標")
s_rev = RV("圖3", "五年自由現金流合計（管理層目標達成）", "本模型反向 Σ 自由現金流", "D"); s_deck = RV("圖3", "五年自由現金流合計（管理層簡報）", "簡報 Σ 自由現金流", "D"); s_fwd = RV("圖3", "五年自由現金流合計（模型基準）", "對照：本模型正向 Σ 自由現金流", "D")
d_tot = RV("圖3", "反向讀法 − 簡報（五年自由現金流）", "差異（本模型 − 簡報）", "D"); d_tot = -d_tot if d_tot > 0 else d_tot
d_comp = RV("圖3", "差異其中：算力", "其中：算力", "D"); d_oth = RV("圖3", "差異其中：其餘", "其中：其餘", "D")
gap_tot = calc("圖1", "2026–2030 差額合計", sm(gap[1:]), "Funding 差額 2026–2030 相加")
gape_tot = calc("圖3", "2026–2030 經濟口徑差額合計", sm(gap_e[1:]), "Cost 經濟口徑差額 2026–2030 相加")
tg_ratio = calc("表4", "管理層目標 ÷ 模型 2030 營收總額", tgt[5] / gross[5], "Reverse 管理層營收目標 ÷ Revenue 總額（2030）")
rd_sh = [calc("圖7", f"研發占總需求 GW {y}", a / b, "研發 GW ÷ 總需求 GW") for y, a, b in zip(YL, rd_gw, need_gw)]
comp_x = calc("圖1", "2030 年算力成本 ÷ 營收淨額", comp[5] / rev[5], "Funding 算力成本 ÷ 營收淨額")
YPK = YL[cov.index(max(cov))]
est26 = N("表6", "FY2026 實績推估", "Revenue", f"E{RB('Revenue', 'FY2026 實績推估')}"); est26_lo = N("表6", "FY2026 實績推估（低）", "Revenue", f"F{RB('Revenue', 'FY2026 實績推估')}"); est26_hi = N("表6", "FY2026 實績推估（高）", "Revenue", f"G{RB('Revenue', 'FY2026 實績推估')}")
d26 = N("表6", "模型 2026 總額 − 實績推估", "Revenue", f"E{RB('Revenue', '模型總額 − FY2026 實績推估')}")
jw = r("Coord", "OpenAI 使用算力年底 GW（2026）")
w_co = N("表6", "2026 年底使用算力：報導值", "Coord", f"C{jw}"); w_wt = N("表6", "2026 年底使用算力：資料中心層配置", "Coord", f"D{jw}"); w_x = N("表6", "報導值 ÷ 配置", "Coord", f"E{jw}")
wt_ver = S("表6", "Wattonomics 快照版本", "Coord", f"C{r('Coord', 'Wattonomics 快照（')}")
actual25 = N("表6", "2025 實際算力支出", "Cost", f"D{RB('Cost', '對照：2025 實際算力支出')}")

# ───────── 1 命題 ─────────
intro = ("模型的命題（模型原文，2026-09-30）：OpenAI 每 VR 等值 GW 的營收能否覆蓋每 GW 全成本；若不能，缺口由誰、以什麼條件融資。"
         "OpenAI 未上市，這個模型是收支模型：沒有目標價、沒有評等，也沒有樂觀／保守情境。金額為十億美元；會計年度＝日曆年；2025 年是校準年。")
c1 = card("c1", "圖 1｜本頁最重要的一張", "核心問題：營收付得起全部成本嗎？",
          f"<b>付不起，而且差距到 2029 年都在擴大。</b>基準：營收（扣 Microsoft 分成後）2026 年 {fmt(rev[1], 0)} → 2030 年 {fmt(rev[5], 0)} {MU}；全成本 {fmt(full[1], 0)} → {fmt(full[5], 0)}。每年差額 2026 年 {fmt(gap[1], 0)}、2028 年 {fmt(gap[3], 0)}、2030 年 {fmt(gap[5], 0)}，五年合計 <b>{fmt(gap_tot, 0)} {MU}</b>。光是算力成本，2030 年就是營收的 {fmt(comp_x, 1)} 倍。",
          bar_chart(YL, [{"name": "營收（扣分成後）", "y": rev, "color": C[0]}, {"name": "全成本", "y": full, "color": C[7]}], MU, split=1),
          "全成本＝算力成本（合約實付＋自有資本支出，現金口徑）＋非算力成本＋股權報酬。算力成本大半是已簽合約的付款，照模型把合約金額攤到各年；攤法是假設。分隔線右邊是預估。",
          "Funding 自由現金流各列；Cost 命題輸出。")
props = [["營收", f"⁠2025 年 {fmt(gross[0], 1)} → 2026 年 {fmt(gross[1], 1)} → 2030 年 {fmt(gross[5], 0)} {MU}（總額）", "2025 年是實際；之後由用戶數、訂閱價、token 量與 API 單價推（假設）"],
         ["算力成本", f"⁠2026 年 {fmt(comp[1], 0)} → 2027 年 {fmt(comp[2], 0)} → 2030 年 {fmt(comp[5], 0)} {MU}", f"其中合約實付 2030 年 {fmt(pay[5], 0)}、自有資本支出 {fmt(own[5], 0)}；合約金額是揭露或報導值，各年攤法是假設"],
         ["覆蓋率（營收 ÷ 全成本）", f"⁠2025 年 {fmt(cov[0], 2)} → 2027 年 {fmt(cov[2], 2)} → 2030 年 {fmt(cov[5], 2)} 倍", "到 2030 年都不到 1 倍"],
         ["資金", f"⁠2026 年已到位 {fmt(raised, 0)}；2027–2030 年還要外部資金累計 {fmt(cum[5], 0)} {MU}", "最低現金 10 是假設；Amazon 條件式 35 不計入基準"],
         ["管理層目標", f"⁠2030 年營收 {fmt(tgt[5], 0)} {MU}，是模型的 {fmt(tg_ratio, 1)} 倍", "只作對照，模型沒有照它校準"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題的答案：<b>不能。覆蓋率 2026 年 {fmt(cov[1], 2)} 倍、2030 年 {fmt(cov[5], 2)} 倍（最高）</b>；缺口靠外部資金，2027–2030 年累計 {fmt(cum[5], 0)} {MU}。",
           table(["命題的一項", "基準怎麼設", "依據與疑點"], props, num_from=9), "標「假設」的項目沒有公司揭露的對應數字。OpenAI 沒有公開財報，模型的歷史數字取自外流財報的轉載（二手）。", "Funding、Cost、Revenue、Reverse 各列。")
sec1 = sec("s1", "1　命題與核心問題", intro) + c1 + t1

# ───────── 2 估值（未上市）─────────
c2 = card("c2", "圖 2", "每一 GW 算力，一年賺多少、花多少？",
          f"<b>2026–2030 年，每 GW 的營收只有全成本的 {pct(min(cov[1:]), 0)}～{pct(max(cov[1:]), 0)}。</b>換算成 VR200 晶片的等值算力，每 GW 一年營收 2027 年 {fmt(u_rev[2], 1)} → 2030 年 {fmt(u_rev[5], 1)} {MU}；每 GW 全成本 {fmt(u_cost[2], 1)} → {fmt(u_cost[5], 1)}，其中算力成本 {fmt(u_comp[2], 1)} → {fmt(u_comp[5], 1)}。成本逐年降，但營收沒有跟上。",
          line_chart(YL[1:], [{"name": "每 GW 營收", "y": u_rev[1:], "color": C[0], "label_pts": [0, 1, 4]}, {"name": "每 GW 全成本", "y": u_cost[1:], "color": C[7], "label_pts": [0, 1, 4]}], MU, ymin=0),
          "分母是供給的 VR 等值 GW（各世代晶片依產出換算成 VR200）。2025 年的等值 GW 很小、比值很大，圖上從 2026 年畫起。本頁的推論：每 GW 營收偏低，和模型裡大部分算力拿去做研發（訓練）、不直接產生營收有關（見圖 7）。",
          "Cost 命題輸出（每 VR 等值 GW 各列）。")
sec2 = sec("s2", "2　估值", "OpenAI 未上市，模型沒有目標價，這一節改看命題的單位經濟：每 GW 的營收對每 GW 的全成本。") + c2

# ───────── 3 敏感度 ─────────
fc = [("模型基準", s_fwd), ("管理層簡報自己的數字", s_deck), ("管理層營收目標達成、支出照模型", s_rev)]
c3 = card("c3", "圖 3", "2026–2030 年總共要燒多少錢？換個讀法差多少？",
          f"<b>模型基準燒 {fmt(-s_fwd, 0)} {MU}，是管理層簡報 {fmt(-s_deck, 0)} 的 {fmt(s_fwd / s_deck, 1)} 倍。</b>最大的差別在營收：把營收換成管理層目標、支出照模型，五年只燒 {fmt(-s_rev, 0)}，2029 年起自由現金流轉正（逐年路徑依模型擬合的 2027–2029 年營收；五年合計不受擬合影響）。簡報自己的數字比這個讀法多燒 {fmt(-d_tot, 0)}（算力 {fmt(d_comp, 0)}、其餘 {fmt(d_oth, 0)}），代表簡報的支出比模型高。",
          hbar_chart([(a, -b) for a, b in fc], MU, colors=[C[7], "#9aa0a6", C[0]], ml=280),
          f"自由現金流＝營收淨額 − 算力成本 − 非算力成本（股權報酬不付現，已加回）。圖上是五年合計的流出。另外兩個讀法：計入 Amazon 有條件的 {fmt(amz, 0)} {MU}，累計外部資金需求由 {fmt(cum[5], 0)} 降到 {fmt(cum_amz[5], 0)}；自有資本支出改按持有成本攤（經濟口徑），五年差額合計由 {fmt(gap_tot, 0)} 變成 {fmt(gape_tot, 0)}。模型有算力換算（合約價、晶片組合）與供應商成本等敏感度，但沒有對資金缺口逐項重算的表，所以沒有龍捲風圖。",
          "Reverse 第七節對帳；Funding 第四節；Cost 經濟口徑。")
sec3 = sec("s3", "3　敏感度", "未上市、沒有目標價，這裡看的是資金缺口對關鍵假設的反應。") + c3

# ───────── 4 反向 ─────────
t4 = card("t4", "表 4", "管理層的營收目標要成立，什麼必須是真的？",
          f"管理層 2030 年營收目標 {fmt(tgt[5], 0)} {MU}，模型是 {fmt(gross[5], 0)}。三選一：API 營收是模型的 <b>{fmt(m_api, 1)} 倍</b>，或訂閱營收是 <b>{fmt(m_sub, 1)} 倍</b>（付費用戶 {fmt(pu / 1000, 2)} → {fmt(pu_need / 1000, 2)} 十億人），或兩者同時 <b>{fmt(m_both, 2)} 倍</b>。",
          table(["條件（2030 年）", "模型基準", "目標成立所需"], [["只靠 API：API 營收", f"{fmt(r_api[5], 0)} {MU}", f"{fmt(m_api, 2)} 倍"], ["只靠訂閱：訂閱營收", f"{fmt(r_sub[5], 0)} {MU}", f"{fmt(m_sub, 2)} 倍"],
                 ["只靠訂閱：付費用戶（百萬人）", fmt(pu, 0), fmt(pu_need, 0)], ["訂閱與 API 同比例放大", "1 倍", f"{fmt(m_both, 2)} 倍"]])
          + fold(table(["由模型走到目標的一種拆法（示意）", MU], [["模型 2030 年營收總額", fmt(gross[5], 0)], ["＋廣告提高到公司內部規劃", fmt(b_ad, 0)], ["＋用戶數提高到公司計畫", fmt(b_user, 0)], ["＋其餘（模型稱核心殘差）", fmt(b_res, 0)], ["＝管理層目標", fmt(tgt[5], 0)]]), "展開：差距可以怎麼拆"),
          f"管理層目標取自投資人簡報的報導（模型註明只作對照）；2026 年 2 月的舊版 2030 年目標是 {fmt(old_tgt, 0)} {MU}。公司計畫 2030 年週用戶 {fmt(wau / 1000, 2)} 十億人。拆法是示意：簡報沒有揭露營收組成，換個順序各項數字會不同。OpenAI 沒有股價，這一節用管理層目標代替「股價隱含的條件」。",
          "Reverse 第一至五節。")
sec4 = sec("s4", "4　反向 DCF", "沒有股價可以倒推；改由管理層的營收目標倒推需要成立的條件。") + t4

# ───────── 5 損益 ─────────
PY = "CDEFGHIJ"; PLY = ["2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"]
plr = lambda nm, lab, exact=False: row("表5", nm, "PL", r("PL", lab, exact=exact), PY, PLY)
p_rev = plr("營收", "營收", True); p_cogs = plr("營業成本", "營業成本"); p_gp = plr("毛利", "毛利", True); p_gm = plr("毛利率", "毛利率"); p_opx = plr("營業費用", "營業費用"); p_op = plr("營業利益", "營業利益", True); p_opm = plr("營業利益率", "營業利益率")
pr = lambda vals, d=1, p=False: [("—" if v is None else pct(v, 0) if p else fmt(v, d)) for v in vals]
c5 = card("c5", "圖 5", "賺不賺錢？虧損往哪裡走？",
          f"<b>虧損比營收還大，而且逐年擴大到 2029 年。</b>營業損失 2025 年 {fmt(-p_op[2], 0)} → 2026 年 {fmt(-p_op[3], 0)} → 2027 年 {fmt(-p_op[4], 0)} → 2029 年 {fmt(-p_op[6], 0)} {MU}；2030 年 {fmt(-p_op[7], 0)}，是當年營收的 {fmt(-p_opm[7], 1)} 倍。",
          bar_chart(PLY[2:], [{"name": "營收（總額）", "y": p_rev[2:], "color": C[0]}, {"name": "營業利益（負＝虧損）", "y": p_op[2:], "color": C[7]}], MU, split=1),
          "模型的標準損益表只做到營業利益：業外、所得稅、淨利與每股盈餘公司未揭露、模型也沒有建。預測年的營業利益等於圖 1 的差額（含股權報酬；算力成本用現金口徑，資本支出當年全額計入，不是折舊）。",
          "PL 第 6–13 列。")
fy = ["", "", "", " 預估", " 預估", " 預估", " 預估", " 預估"]
t5 = tcard("t5", "表 5", "標準損益表（2024–2025 年取自外流財報的轉載，2026–2030 年是模型預估）",
           f"營收 2025 年 {fmt(p_rev[2], 1)} → 2026 年 {fmt(p_rev[3], 1)} → 2028 年 {fmt(p_rev[5], 0)} {MU}；毛利率 2026 年 {pct(p_gm[3], 0)}、2028 年 {pct(p_gm[5], 0)}、2030 年 {pct(p_gm[7], 0)}。毛利率高，是因為訓練算力列在營業費用；推論只占算力成本的一小部分（2030 年 {fmt(c_inf[5], 0)}，研發 {fmt(c_rd[5], 0)} {MU}），前提是牌價每年只跌約 9%、用量跟著少增（假設價格彈性合計 −1）。",
           table([MU] + [y + f for y, f in zip(PLY, fy)], [["營收"] + pr(p_rev), ["營業成本"] + pr(p_cogs), ["毛利"] + pr(p_gp), ["　毛利率"] + pr(p_gm, p=True), ["營業費用"] + pr(p_opx), ["營業利益"] + pr(p_op), ["　營業利益率"] + pr(p_opm, p=True)]),
           "「—」＝未揭露。只有兩年實績可用（2023 年全部未揭露、2024 年只有營收）。營業成本＝推論用的算力成本；研發（訓練）用與閒置的算力列在營業費用。", "PL 第 5–13 列。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ───────── 6 驅動因子 ─────────
api_sh = [calc("圖6", f"API 占營收總額 {y}", a / b, "API 營收 ÷ 營收總額") for y, a, b in zip(YL, r_api, gross)]
ms_cum = N("圖6", "Microsoft 分成累計上限（2029 年起）", "Revenue", f"I{RB('Revenue', 'Microsoft 分成累計')}")
c6 = card("c6", "圖 6", "營收由哪幾塊組成？",
          f"<b>成長主要靠 API。</b>API 營收 2025 年 {fmt(r_api[0], 1)} → 2026 年 {fmt(r_api[1], 1)} → 2030 年 {fmt(r_api[5], 0)} {MU}，占總額 {pct(api_sh[0], 0)} → {pct(api_sh[5], 0)}；訂閱 {fmt(r_sub[0], 1)} → {fmt(r_sub[5], 0)}；廣告 2030 年只有 {fmt(r_ad[5], 1)}。企業端（席位＋API）占比 2025 年 {pct(ent[0], 0)} → 2030 年 {pct(ent[5], 0)}。",
          bar_chart(YL, [{"name": "訂閱", "y": r_sub, "color": C[0]}, {"name": "API", "y": r_api, "color": C[1]}, {"name": "廣告", "y": r_ad, "color": C[2]}], MU, stacked=True, split=1)
          + fold(table([MU] + YL, [["訂閱"] + pr(r_sub), ["　其中企業席位"] + pr(r_seat), ["API"] + pr(r_api), ["廣告"] + pr(r_ad), ["營收總額"] + pr(gross), ["Microsoft 分成"] + pr(ms), ["營收淨額"] + pr(rev)]), "展開分項營收表"),
          f"訂閱＝付費人數 × 實收月費 × 12；API＝計費 token × 有效單價；廣告＝看得到廣告的用戶 × 每人營收。2025 年對實際營收校準。圖上是總額；Microsoft 分成累計到 {fmt(ms_cum, 0)} {MU}為止（模型的設定），2030 年起不再分。",
          "Revenue 第三至五節。")
sec6 = sec("s6", "6　驅動因子（含分項營收推導）") + c6

# ───────── 7 專屬 ─────────
c7 = card("c7", "圖 7", "這一檔的「量」：算力用在哪裡？",
          f"<b>簽下的算力遠多於服務客戶所需，剩下的模型都算研發（訓練）。</b>總需求 2026 年 {fmt(need_gw[1], 1)} → 2027 年 {fmt(need_gw[2], 1)} → 2030 年 {fmt(need_gw[5], 1)} GW，研發占 {pct(rd_sh[1], 0)} → {pct(rd_sh[2], 0)} → {pct(rd_sh[5], 0)}。供給（合約＋自建）2030 年 {fmt(sup_gw[5], 1)} GW。2027 年跳升主要來自 Oracle 合約（2027 年平均 {fmt(s_or[2], 1)} GW、付 {fmt(p_or[2], 0)} {MU}；2028 年起全部交付，每年付 {fmt(p_or[3], 0)}）。",
          bar_chart(YL, [{"name": "推論（服務客戶）", "y": inf_gw, "color": C[0]}, {"name": "研發（訓練）", "y": rd_gw, "color": C[1]}, {"name": "閒置", "y": idle_gw, "color": "#c9cdd2"}], "GW", stacked=True, split=1),
          f"GW 是實體 IT 電力口徑。供給由合約推：揭露 GW 的合約照揭露值，其餘用付款金額 ÷ 每 GW 合約價（假設）反推。2026 年起，研發 GW 在模型裡是「供給扣掉閒置與推論後的餘額」（推論優先、其餘歸研發），所以供給多少、研發就多少；研發算力成本 2030 年 {fmt(c_rd[5], 0)}、推論 {fmt(c_inf[5], 0)} {MU}。研發（含人事）占全部營運成本 2027 年 {pct(q3[2], 0)}、2030 年 {pct(q3[5], 0)}。",
          "Compute 第八至十節；Cost 第二、六節。")
c8 = card("c8", "圖 8", "錢從哪裡來？還缺多少？",
          f"<b>2026 年募到的 {fmt(raised, 0)} {MU}，2027 年就幾乎用完。</b>之後每年要再找外部資金：2027 年 {fmt(ext[2], 0)}、2028 年 {fmt(ext[3], 0)}、2029 年 {fmt(ext[4], 0)}、2030 年 {fmt(ext[5], 0)}，累計 <b>{fmt(cum[5], 0)} {MU}</b>。",
          bar_chart(YL[1:], [{"name": "自由現金流", "y": fcf[1:], "color": C[7]}, {"name": "當年要再找的外部資金", "y": ext[1:], "color": C[1]}], MU),
          f"規則（模型的設定）：先用手上現金，再用已到位的融資，年底現金低於最低現金（10 {MU}，假設）的部分就是當年外部資金需求。模型沒有回答「由誰、以什麼條件」出這筆錢。另有只列示、不算資金來源的項目：Nvidia 擔保與晶片融資（後者洽談中）兩項或有負債合計 {fmt(cont, 0)}、表外承諾 {fmt(offbs, 0)} {MU}（報導值）。",
          "Funding 第一至五節。")
sec7 = sec("s7", "7　OpenAI 專屬：算力與資金", "本頁的歸納：OpenAI 簽了大量算力合約；這些合約付不付得出來，關係到上游個股的「量」。") + c7 + c8

# ───────── 8 對帳 ─────────
t6 = tcard("t6", "表 6", "模型和實績、和資料中心層對得起來嗎？",
           f"營收對得上：模型 2026 年 {fmt(gross[1], 1)}，用到 11 月的實績推估是 {fmt(est26, 1)}（{fmt(est26_lo, 1)}～{fmt(est26_hi, 1)}）{MU}，差 {fmt(d26, 1)}。<b>量還不能判定：</b>OpenAI 2026 年底使用算力的第三方報導值 {fmt(w_co, 0)} GW，資料中心層有逐站證據的配置是 {fmt(w_wt, 2)} GW（只計有證據的站點，是下界），報導值是它的 {fmt(w_x, 1)} 倍；模型只列參考、不判定。",
           table(["對照項目", "本模型／報導值", "對照值", "說明"], [[f"2026 年營收總額（{MU}）", fmt(gross[1], 1), f"{fmt(est26, 1)}（{fmt(est26_lo, 1)}～{fmt(est26_hi, 1)}）", "對照值＝前三季＋第四季推估"], [f"2026 年營收：管理層目標（{MU}）", fmt(gross[1], 1), fmt(tgt[1], 0), "模型略低於目標"],
                  ["2026 年底使用算力（GW）", fmt(w_co, 0), fmt(w_wt, 2), f"報導值對資料中心層配置（{esc(wt_ver.split('｜')[0])}）"], [f"2025 年算力支出（{MU}）", fmt(comp[0], 1), fmt(actual25, 1), "模型的合約實付對實際支出"],
                  [f"2026–2030 年自由現金流合計（{MU}）", fmt(s_fwd, 0), fmt(s_deck, 0), "模型基準對管理層簡報"]], num_from=9),
           f"模型的協調頁說明：營收與層級的每 GW 營收是同一個來源校準的，不能當獨立對照；所以沒有可判定的項目。報導值與配置值都出自資料中心層的資料，報導值不是公司實績。對照的是資料中心層 {esc(wt_ver.split('｜')[0])}。",
           "Revenue 第六節與 2026 實績推估段；Coord D、E 節；Reverse 第七節。")
sec8 = sec("s8", "8　對帳") + t6

# ───────── 9 資料狀態 ─────────
res = [d.get("E") for j, d in sorted(k.idx["Checks"].items()) if j > 4 and isinstance(d.get("A"), str) and re.match(r"C\d+", d["A"])]
n_ok = calc("表7", "檢查頁 OK 項數", float(sum(1 for x in res if x == "OK")), "Checks E 欄計數"); n_err = calc("表7", "檢查頁 ERR 項數", float(sum(1 for x in res if x == "ERR")), "Checks E 欄計數"); n_warn = calc("表7", "檢查頁 WARN 項數", float(sum(1 for x in res if x == "WARN")), "Checks E 欄計數")
t7 = tcard("t7", "表 7", "模型自己的檢查都通過嗎？這份資料多新？",
           f"模型版本 {ver}（{re.search(r"/(\d{4})(\d\d)(\d\d)_", k.wb.rel).expand(r"\1-\2-\3")}）。檢查頁：通過 {fmt(n_ok, 0)} 項、錯誤 {fmt(n_err, 0)} 項、提示 {fmt(n_warn, 0)} 項。2026 年營收已對到 11 月的實績推估。",
           table(["項目", "狀態"], [["模型版本", ver], ["檢查頁", f"通過 {fmt(n_ok, 0)}／錯誤 {fmt(n_err, 0)}／提示 {fmt(n_warn, 0)}"], ["歷史數字來源", "外流財報的轉載與報導（二手）；OpenAI 沒有公開財報"], ["資料中心層快照", esc(wt_ver)], ["股價", "未上市，無"]]),
           "提示（WARN）是超出期望但不計入錯誤的項目；只列示（INFO）的不計。", "Checks；README；Coord。")
inval = box("什麼情況會推翻「營收付不起成本、要大量外部資金」（可觀察）", [
    f"<b>營收</b>：2027 年營收若明顯高於模型的 {fmt(gross[2], 0)} {MU}、往模型依管理層 2026、2030 年目標與五年合計擬合的 2027 年路徑值 {fmt(tgt[2], 0)} 靠近（簡報沒有揭露 2027–2029 年），缺口會快速縮小（營收照目標時，五年只燒 {fmt(-s_rev, 0)}）。",
    f"<b>合約付款</b>：算力成本大半是合約。Oracle、Microsoft 的付款時程若延後或重談，{fmt(comp[2], 0)}（2027 年）這個數字會降。",
    f"<b>融資</b>：2028 年起每年要 {fmt(min(ext[3:]), 0)}～{fmt(max(ext[3:]), 0)} {MU}。看得到的訊號是新一輪募資的金額與條件、上市進度、供應商融資。",
    "<b>每季可觀察</b>：年化營收的報導、付費用戶數、API 價格調整、新簽或改簽的算力合約。"])
pend = box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", [
    f"<b>量的對照。</b>第三方報導的 2026 年底使用算力 {fmt(w_co, 0)} GW，資料中心層有逐站證據的配置 {fmt(w_wt, 2)} GW（下界）。對照的是資料中心層 {esc(wt_ver.split('｜')[0])}。",
    "<b>研發算力是餘額。</b>模型假設簽下的算力留一成閒置、其餘都會用掉（扣掉推論後全算研發）。若 OpenAI 實際上延後取用或轉售，算力成本與資金缺口都會比模型小。這是判斷題，尚未決定。預設：維持。",
    f"<b>Amazon 條件式 {fmt(amz, 0)} {MU}。</b>基準不計入。預設：維持，條件成就再計入。"], cls="pend")
limits = box("模型的已知限制", [
    "OpenAI 沒有公開財報：歷史數字是二手轉載，合約金額與 GW 多為報導值。",
    "沒有目標價、評等、樂觀／保守情境，也沒有對資金缺口逐項重算的敏感度表。",
    "算力成本用現金口徑（資本支出當年全額計入）；損益只做到營業利益。",
    "未揭露 GW 的合約，GW 由付款 ÷ 每 GW 合約價（假設）反推。"])
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + limits

# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p>OpenAI 未上市，模型沒有目標價與評等。基準：扣分成後營收 2026 年 {fmt(rev[1], 0)} → 2030 年 {fmt(rev[5], 0)} {MU}；2030 年全成本 {fmt(full[5], 0)}，<b>營收只付得起 {pct(cov[5], 0)}</b>。2027–2030 年還要外部資金累計 {fmt(cum[5], 0)}。"
          f"管理層 2030 年營收目標是模型的 {fmt(tg_ratio, 1)} 倍。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [f"<b>付不起。</b>覆蓋率（營收 ÷ 全成本）2026 年 {fmt(cov[1], 2)}、2027 年 {fmt(cov[2], 2)}、2030 年 {fmt(cov[5], 2)} 倍；五年差額合計 {fmt(gap_tot, 0)} {MU}。",
       f"<b>缺口靠外部資金。</b>2026 年到位的 {fmt(raised, 0)} 在 2027 年幾乎用完；2027–2030 年累計還要 {fmt(cum[5], 0)} {MU}，由誰出、什麼條件，模型沒有答案。",
       f"<b>關鍵在營收。</b>管理層 2030 年目標 {fmt(tgt[5], 0)}，模型 {fmt(gross[5], 0)} {MU}。目標達成的話五年只燒 {fmt(-s_rev, 0)}；要達成，例如只靠 API 的話要是模型的 {fmt(m_api, 1)} 倍。",
       f"<b>量：簽下的算力遠多於服務客戶所需。</b>2030 年總需求 {fmt(need_gw[5], 1)} GW，研發占 {pct(rd_sh[5], 0)}（這是餘額：模型假設簽下的算力留一成閒置，扣掉推論後全算研發，不是公司說的用途）。第三方報導 2026 年底使用算力 {fmt(w_co, 0)} GW，資料中心層有逐站證據的只有 {fmt(w_wt, 2)} GW（下界），模型不判定。",
       "<b>最需要觀察：</b>下一輪募資的金額與條件（誰出錢）；年化營收對管理層目標的進度；已簽算力合約有沒有延後取用或轉售。OpenAI 沒有公開財報，這些只能從報導與交易對手的財報看。"]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [("2026 年營收（總額）", fmt(gross[1], 1), MU, f"實績推估 {fmt(est26, 1)}"), ("2030 年營收（總額）", fmt(gross[5], 0), MU, f"管理層目標 {fmt(tgt[5], 0)}"), ("2030 年全成本", fmt(full[5], 0), MU, f"算力 {fmt(comp[5], 0)}"),
         ("2030 年覆蓋率", fmt(cov[5], 2), "倍", "營收 ÷ 全成本"), ("累計外部資金需求", fmt(cum[5], 0), MU, "2027–2030 年"), ("2030 年供給算力", fmt(sup_gw[5], 1), "GW", f"研發占需求 {pct(rd_sh[5], 0)}")]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v2.3（2026-12-28 隨模型 v0.6.10 重出；Oracle 合約改照交付速度付款，2027 年由約 60 降為 26）｜模型 {ver}｜未上市、無股價｜金額：十億美元"
foot = (f"資料：{os.path.basename(k.wb.rel)}（收支模型計算程式的輸出）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。"
        "OpenAI 未上市，本頁沒有目標價與評等。")
body = (sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9).replace("⁠", "").replace("⁡", "")
out = page("OpenAI（未上市）個股閱讀頁", sub, RATE, banner, tiles, obs, navs, body, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
