"""Ouster（OUST）個股閱讀頁 v2.1。用法：python3 ouster.py 輸出.html 清單.json（在 company-models 根目錄執行）。
模型 v0.2（2026-12-24，已含 2026 年第三季財報）。圖 1 回答「現價要成立，市場要給多高的倍數、出貨要長多快」。本頁不改模型任何輸入。
會計年度＝日曆年（FY2026＝2026 年）。"""
import sys
from swp import *

P = "Ouster"
# 2026-12-24：收盤改讀實體 AI 地圖收盤檔（原寫死 12-21 的 30.75），日期隨模型換價
import csv as _csv, glob as _glob, openpyxl as _ox
_q = {r["tk"]: r for r in _csv.DictReader(open("physical_ai/map/data/prices.csv", encoding="utf-8"))}["OUST"]
_pd = [r[4].value for r in _ox.load_workbook(_glob.glob("physical_ai/ouster/dist/*Ouster個股模型_v*.xlsx")[0], data_only=True)["In"].iter_rows() if r[0].value == "px_date"][0]
MD, MDF = f"{_pd:%m-%d}", f"{_pd:%Y-%m-%d}"
s = S(P, "physical_ai/ouster/dist/*Ouster個股模型_v*.xlsx", "美元", "百萬美元", float(_q["close"]), _q["date"],
      "Yahoo Finance 日線 OUST（physical_ai/map/data/prices.csv，每週換價 2026-12-22 抓取）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1
In = lambda key, col="E": N("輸入", f"In {key}（{col} 欄）", "In", f"{col}{s.find('In', key)}")

tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 9, '加權目標價')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 10, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價（EV ÷ 營收）", "Val", f"B{A('Val', 11, 'Comparable 目標價（EV')}")
px = N("橫幅", f"模型現價（{MDF}）", "Val", f"B{A('Val', 13, '現價')}")
rate_m = Sx("橫幅", "模型投資建議（模型現價）", "Val", f"B{A('Val', 19, '投資建議')}")
gate = Sx("對帳", "入不敷出判定", "Val", f"B{A('Val', 18, '入不敷出判定')}")
gate_v = N("對帳", "收支關卡：情境 B FY2026–FY2030 自由現金流合計", "Val", f"B{A('Val', 17, '入不敷出判定用')}")
up = calc("橫幅", "上檔空間（收盤）", U(tp), "加權目標價 ÷ 收盤 − 1")
rate = rating(up)
assert rate == rate_m == "強力放空" and gate == "不通過"
dist = calc("橫幅", "距放空邊界（百分點，收盤）", (-0.5 - up) * 100, "（−50% − 上檔空間）× 100")
px_up1 = calc("橫幅", "升一級（放空）所需加權目標價（收盤）", 0.5 * s.px2, "收盤 × 0.5")
dcfS = s.row("表2", "情境現金流折現", "Val", A("Val", 4, "DCF 情境價值"), "BCD", SC)
cmpS = s.row("表2", "情境同業比較", "Val", A("Val", 6, "Comparable（相對倍數調整後"), "BCD", SC)
tpS = s.row("表2", "情境目標價", "Val", A("Val", 7, "各情境目標價"), "BCD", SC)
fcfS = s.row("對帳", "FY2026–FY2030 自由現金流合計", "Val", A("Val", 16, "收支關卡"), "BCD", SC)
liqB = N("命題", "情境 B 最低年末淨現金（FY2026–FY2030）", "Val", f"B{A('Val', 20, '期間流動性：情境 B')}")
liqC = N("命題", "情境 C 最低年末淨現金（FY2026–FY2032）", "Val", f"B{A('Val', 21, '期間流動性：情境 C')}")
wacc_s = Sx("估值", "折現率／股權成本／永續成長／RONIC", "Val", f"B{A('Val', 31, 'WACC')}")
peer = N("命題", "同業 EV ÷ 營收中位數（4 家）", "Val", f"B{A('Val', 33, '同業 EV ÷ 營收中位數')}")
rel_now = N("命題", f"現行相對倍數（{MDF}）", "Val", f"B{A('Val', 34, '現行相對倍數')}")
ev_tp = N("命題", "加權目標價隱含 EV ÷ FY2027 營收", "Val", f"B{A('Val', 37, '隱含 EV ÷ FY2027 營收')}")
ev_px = N("命題", "模型現價隱含 EV ÷ FY2027 營收", "Val", f"B{A('Val', 38, '現價隱含 EV ÷ FY2027 營收')}")
cons = N("估值", "賣方平均目標價（2026-11-21）", "Val", f"B{A('Val', 40, '市場共識目標價')}")
sh_v = In("sh_v"); cash_v = In("cash_v"); lease_v = In("lease_v"); w_dcf = In("w_dcf")
lug_b = In("lug_B"); fade = In("fade_lu"); asd = In("asd_B"); pgm_b = In("pgm_B"); oxg_b = In("oxg_B")
ev_hi = In("ev_med", "F")

Y = [f"FY{y}" for y in range(2023, 2033)]
COLS = "CDEFGHIJKL"
revS = [s.row("命題", f"營收（{n}）", "PL", A("PL", r, "營收（合併）"), COLS, Y) for n, r in zip(SC, (13, 51, 89))]
omS = [s.row("命題", f"營業利益率（{n}）", "PL", A("PL", r, "營業利益率"), COLS, Y) for n, r in zip(SC, (23, 61, 99))]
rev, om = revS[1], omS[1]
oi = s.row("命題", "營業利益（基準）", "PL", A("PL", 60, "營業利益"), COLS, Y)
gmr = s.row("命題", "毛利率（基準）", "PL", A("PL", 57, "毛利率"), COLS, Y)
opx = s.row("命題", "營業費用（基準）", "PL", A("PL", 59, "營業費用"), COLS, Y)
units = s.row("命題", "LiDAR 出貨量（千顆，基準）", "PL", A("PL", 45, "LiDAR 出貨量"), COLS[2:], Y[2:])
asp = s.row("命題", "LiDAR ASP（美元／顆，基準）", "PL", A("PL", 46, "LiDAR ASP"), COLS[2:], Y[2:])
fcf = s.row("命題", "自由現金流（基準）", "PL", A("PL", 75, "自由現金流扣股利"), COLS[3:], Y[3:])
ncash = s.row("命題", "年末淨現金（基準）", "PL", A("PL", 76, "年末淨現金"), COLS[3:], Y[3:])
g = [None] + [calc("命題", f"營收年增 {y}", rev[i] / rev[i - 1] - 1, "PL 營收 ÷ 前一年 − 1") for i, y in enumerate(Y) if i > 0]
g_u26 = calc("命題", "FY2026 LiDAR 出貨年增（上限）", units[1] / units[0] - 1, "PL!F45 ÷ E45 − 1（FY2025 是「逾 2.5 萬顆」的下限）")
om_maxB = max(om[3:]); om_maxA = max(omS[0][3:])

q_rev = N("證據", "Q3'26 營收", "Q", f"E{A('Q', 5, '營收')}")
q_pgm = N("證據", "Q3'26 產品毛利率", "Q", f"E{A('Q', 14, '產品毛利率')}")
pgm9 = N("證據", "2026 前九個月產品毛利率", "Q", "F14")
rev9 = N("證據", "2026 前九個月營收", "Q", "F5")
rev9_25 = N("證據", "2025 前九個月營收", "Q", f"F{A('Q', 25, '2025 前九個月營收')}")
sbc9 = N("證據", "2026 前九個月股份支付", "Q", f"F{A('Q', 19, '2026 前九個月股份支付')}")
raise9 = N("證據", "2026 前九個月增資淨額", "Q", f"F{A('Q', 23, '2026 前九個月增資淨額')}")
q_oi = N("證據", "Q3'26 營業利益", "Q", f"E{A('Q', 9, '營業利益')}")
g9 = calc("證據", "2026 前九個月營收年增", rev9 / rev9_25 - 1, "Q!F5 ÷ F25 − 1")
sbc_r = calc("證據", "2026 前九個月股份支付 ÷ 營收", sbc9 / rev9, "Q!F19 ÷ F5")
assert "7,000" in str(raw("Q", "A27"))

A("Recon", 3, "FY2027 營收（模型）vs 現價隱含"); A("Recon", 5, "FY2027 營收年增"); A("Recon", 6, "FY2027 產品毛利率"); A("Recon", 7, "FY2027 營業費用年增")
A("Recon", 9, "2026 年第四季營業利益"); A("Recon", 10, "FY2027 LiDAR 出貨"); A("Recon", 15, "2026 前九個月自由現金流")
r_ntm = N("對帳", "現價隱含的未來 12 個月營收（市值 ÷ Forward PS）", "Recon", "C3")
cap27 = N("對帳", "公司產能（2027 年底年化，千顆）", "Recon", "C10")
fcf9 = N("對帳", "2026 前九個月自由現金流", "Recon", "B15")
q4oi = N("對帳", "2026 年第四季營業利益（模型隱含）", "Recon", "B9")
rr = [[str(raw("Recon", f"A{i}")).split("（")[0].split(" vs")[0] + "　vs　" + str(raw("Recon", f"A{i}")).split("vs ")[-1][:30],
       fmt(N("表8", f"Recon 第 {i} 列 模型", "Recon", f"B{i}"), 3 if abs(raw("Recon", f"B{i}")) < 2 else 1),
       fmt(N("表8", f"Recon 第 {i} 列 對照", "Recon", f"C{i}"), 3 if abs(raw("Recon", f"C{i}")) < 2 else 1)] for i in (3, 5, 6, 7, 9, 10, 15)]
for i, k in ((19, "rel_k"), (20, "rel_k"), (21, "oxg_adj"), (22, "oxg_adj"), (23, "lug_B"), (24, "lug_B")):
    assert raw("Recon", f"B{i}") == k, (i, raw("Recon", f"B{i}"))
k_need = N("表4", "目標價＝模型現價所需相對倍數係數", "Recon", "C19"); k_up = N("表4", "升一級所需相對倍數係數（模型現價）", "Recon", "C20")
ox_need = Sx("表4", "目標價＝模型現價所需營業費用年增平移", "Recon", "C21"); ox_up = Sx("表4", "升一級所需營業費用年增平移（模型現價）", "Recon", "C22")
lu_need = N("表4", "目標價＝模型現價所需 FY2027 出貨年增", "Recon", "C23"); lu_up = N("表4", "升一級所需 FY2027 出貨年增（模型現價）", "Recon", "C24")
assert "無解" in ox_need

s.sens()
EXV = {"ev_med", "g_cap", "int_r", "sh_v"}  # 同業倍數、永續成長、現金收益率、股數歸估值面
for x in s.sens_rows:
    x["val"] = x["val"] or x["key"] in EXV
for k, v in s.pairs:
    v["val"] = v["val"] or k in EXV
R = lambda key, side, nth=0: [x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side][nth]
byr = {x["r"]: x for x in s.sens_rows}
tp_A = byr[R("w_A", "組合")]["tp"]
tp_lu = byr[R("lug_B", "高")]["tp"]; tp_fd = byr[R("fade_lu", "高")]["tp"]
tp_evh = byr[R("ev_med", "高")]["tp"]; tp_ev2 = byr[R("ev_med", "組合")]["tp"]
r_k = R("rel_k", "高"); tp_k = byr[r_k]["tp"]; k1 = N("圖1", "相對倍數係數高案（現行相對倍數）", "Sens", f"D{r_k}")
tp_w9 = byr[R("wacc_adj", "組合")]["tp"]
tp_ox = byr[R("oxg_adj", "低")]["tp"]; tp_pg = byr[R("pgm_adj", "高")]["tp"]; tp_as = byr[R("asd_B", "低")]["tp"]
tp_sh = byr[R("sh_v", "高")]["tp"]
assert "Ambarella" in byr[R("ev_med", "組合")]["label"] and "9%" in byr[R("wacc_adj", "組合")]["label"]
# 相對倍數係數只放大同業比較裡的企業價值部分（淨現金不放大）：由基準與高案兩點反推，算出「目標價＝收盤」所需係数
cmp_k1 = calc("圖1", "高案的同業比較值", (tp_k - w_dcf * tp_dcf) / (1 - w_dcf), "（Sens 高案加權目標價 − DCF 權重 × DCF）÷（1 − DCF 權重）")
evp = calc("圖1", "同業比較裡的企業價值部分（每股，係數 1）", (cmp_k1 - tp_cmp) / (k1 - 1), "（上一列 − Val!B11）÷（係數高案 − 1）")
k_chk = calc("圖1", "核對：模型現價所需係數（本頁算法）", 1 + ((px - w_dcf * tp_dcf) / (1 - w_dcf) - tp_cmp) / evp, "同下，現價用 Val!B13")
assert abs(k_chk - k_need) < 0.02, (k_chk, k_need)
k_now = calc("圖1", "目標價＝收盤所需相對倍數係數", 1 + ((s.px2 - w_dcf * tp_dcf) / (1 - w_dcf) - tp_cmp) / evp, "1 ＋（（收盤 − DCF 權重 × DCF）÷（1 − DCF 權重）− Val!B11）÷ 企業價值部分")
ev_now = calc("命題", "收盤隱含 EV ÷ FY2027 營收（基準）", (ev_px * rev[4] + (s.px2 - px) * sh_v) / rev[4], "（Val!B38 × FY2027 營收 ＋（收盤 − 模型現價）× 股數）÷ FY2027 營收")
ev_self = N("命題", f"Ouster EV ÷ 未來 12 個月營收（{MDF}）", "Val", f"B{A('Val', 32, '現行 EV ÷ 未來 12 個月營收')}")
ev_ntm_now = calc("命題", "收盤的 EV ÷ 未來 12 個月營收", ev_self * ev_now / ev_px, "Val!B32 × 收盤 EV ÷ 模型現價 EV（分母不變）")
rel_close = calc("命題", "收盤的相對同業倍數", ev_ntm_now / peer, "上一列 ÷ Val!B33")
k_up_now = calc("表4", "改為放空所需相對倍數係數（收盤）", 1 + ((0.5 * s.px2 - w_dcf * tp_dcf) / (1 - w_dcf) - tp_cmp) / evp, "同 k_now，目標改為收盤 × 0.5")
rel_m = calc("命題", "收盤的相對同業倍數（分母用模型 FY2027 營收）", ev_now / peer, "收盤 EV ÷ FY2027 營收 ÷ Val!B33")
rng = f"{fmt(min(rel_m, rel_close), 1)}～{fmt(max(rel_m, rel_close), 1)}"
for nm, v in (("只看樂觀情境", tp_A), ("相對倍數維持現況", tp_k)):
    calc("圖1", f"{nm} 相對收盤", U(v), "該值 ÷ 收盤 − 1")

ways = [("現金流折現", tp_dcf), ("同業比較（EV ÷ 營收）", tp_cmp), ("模型目標價（兩法各半）", tp), ("費用年增每年少 4 個百分點", tp_ox),
        ("FY2027 出貨年增 70%（模型 50%）", tp_lu), ("出貨增速放慢得少（衰減係數取高）", tp_fd), ("折現率降到 9%", tp_w9),
        ("同業倍數取最高的一家（Ambarella）", tp_evh), ("Ouster 維持現行相對同業的溢價", tp_k), ("只看樂觀情境", tp_A)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現價要成立，市場要給多高的倍數、出貨要長多快？",
          f"<b>倍數要到同業中位數的 {fmt(k_now, 1)} 倍，現在約 {rng} 倍。</b>收盤 {fmt(s.px2, 2)} {UN} 的企業價值約是未來 12 個月營收的 {fmt(ev_ntm_now, 1)} 倍，同業中位數 {fmt(peer, 2)} 倍，溢價約 {fmt(rel_close, 1)} 倍（分母改用模型 FY2027 營收是 {fmt(rel_m, 1)} 倍）。"
          f"就算 Ouster 永遠保有 {MD} 的溢價（{fmt(rel_now, 1)} 倍），目標價也只有 {fmt(tp_k, 1)} {UN}（{spct(U(tp_k))}），因為另一半的現金流折現只值 {fmt(tp_dcf, 1)}。"
          f"要等於收盤，溢價要到 {fmt(k_now, 1)} 倍。最寬鬆的換法（只看樂觀情境）{fmt(tp_A, 1)}，仍低 {pct(-U(tp_A), 0)}。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=320),
          f"長條顏色＝該算法照評等規則的評等（用收盤算）。除前三列外，每一列是模型改一項輸入後整本重算的加權目標價。收盤的溢價是本頁把 Val!B32 按收盤換算（未來 12 個月營收不變）。「溢價要到 {fmt(k_now, 1)} 倍」是本頁由基準與高案兩點反推（相對倍數只放大企業價值、不放大淨現金）；用模型現價 {fmt(px, 2)} 算得 {fmt(k_chk, 2)}，與模型反解 {fmt(k_need, 2)} 一致。",
          "Val!B9:B11、B33:B38；Sens 頁 w_A、lug_B、fade_lu、ev_med、rel_k、wacc_adj、oxg_adj 案；Recon!C19。")

g_asp26 = calc("證據", "FY2026 推導單價年增", asp[1] / asp[0] - 1, "PL ASP 列 FY2026 ÷ FY2025 − 1")
g_lr27 = calc("證據", "FY2027 LiDAR 營收年增（模型，出貨 × 單價）", units[2] * asp[2] / (units[1] * asp[1]) - 1, "PL 出貨 × ASP，FY2027 ÷ FY2026 − 1")
T1 = [["出貨會長，但沒有市場想的快",
       f"FY2027 LiDAR 出貨年增 {pct(lug_b, 0)}，之後每年乘 {fmt(fade, 2)} 遞減；FY2032 出貨 {fmt(units[-1], 0)} 千顆 " + TG("Assumed"),
       f"FY2025 出貨逾 {fmt(units[0], 0)} 千顆 " + TG("Verified") + "；Q3'26 單季逾 7,000 顆（法說會說法換算） " + TG("Interested-party") + f"；模型 FY2026 取 {fmt(units[1], 0)} 千顆（年增最多 {pct(g_u26, 0)}） " + TG("Assumed") + f"；公司產能 2027 年底年化 {fmt(cap27, 0)} 千顆 " + TG("Interested-party"),
       f"<b>看空的核心之一。</b>FY2027 年增要到 {pct(lu_up, 1)} 才會改為放空；要讓目標價等於現價 {fmt(px, 2)}，年增要 {pct(lu_need, 0)}"],
      ["單價每年降",
       f"ASP 每年降 {pct(asd, 0)}（取實體 AI 感知零組件線的基準）：FY2026 約 {fmt(asp[1], 0)} → FY2032 約 {fmt(asp[-1], 0)} 美元／顆 " + TG("Derived"),
       f"<b>最近一年的方向相反：</b>推導單價 FY2025 約 {fmt(asp[0], 0)} → FY2026 約 {fmt(asp[1], 0)} 美元（{spct(g_asp26, 0)}），今年的成長同時來自單價與產品組合，不是只靠出貨 " + TG("Derived") + "；降價的依據是中國廠（禾賽、速騰）競爭，尚未在 Ouster 的數字裡出現",
       f"出貨加速與降價兩個假設互相抵銷，合起來 FY2027 LiDAR 營收年增 {pct(g_lr27, 0)}，接近公司長期框架 30%–50% 的下緣；降幅改 6% 目標價 {fmt(tp_as, 1)} {UN}，仍強力放空"],
      ["毛利率已經在公司框架上緣",
       f"產品毛利率 FY2027 起 {pct(pgm_b, 0)}（公司長期框架 35%–40% 上緣） " + TG("Assumed"),
       f"2026 前九個月 {pct(pgm9, 1)}、Q3'26 {pct(q_pgm, 1)} " + TG("Derived"),
       f"不是看空的理由：毛利率加 4 個百分點，目標價 {fmt(tp_pg, 1)} {UN}，仍強力放空"],
      ["費用吃掉毛利，基準情境到 FY2032 都不賺錢",
       f"營業費用（含股份支付）每年 +{pct(oxg_b, 0)}（公司框架 5%–8% 上緣）；基準情境營業利益率最高 {pct(om_maxB, 1)} " + TG("Assumed"),
       f"2026 前九個月股份支付 {fmt(sbc9, 1)} 百萬美元，占營收 {pct(sbc_r, 0)}；Q3'26 營業利益 {fmt(q_oi, 1)} " + TG("Verified"),
       f"<b>看空的核心之二。</b>費用年增每年少 4 個百分點，目標價 {fmt(tp_ox, 1)}，仍強力放空；只有樂觀情境營業利益率會到 {pct(om_maxA, 0)}"],
      ["錢夠用，但靠增資",
       f"基準情境 FY2026–FY2030 自由現金流合計 {fmt(gate_v, 0)} 百萬美元，最低年末淨現金 {fmt(liqB, 0)}；保守情境會用完（{fmt(liqC, 0)}）",
       f"2026 前九個月自由現金流 {fmt(fcf9, 1)}、增資淨額 {fmt(raise9, 1)} 百萬美元 " + TG("Verified"),
       f"基準情境不必再增資；股數由 {fmt(sh_v, 0)} 增到 77 百萬股，目標價 {fmt(tp_sh, 1)}"],
      ["市場給的倍數",
       f"同業 EV ÷ 營收中位數 {fmt(peer, 2)} 倍（Mobileye、Ambarella、禾賽、速騰）× FY2028 營收＋FY2027 年底淨現金；目標價隱含 {fmt(ev_tp, 2)} 倍",
       f"收盤的 EV ÷ 未來 12 個月營收約 {fmt(ev_ntm_now, 1)} 倍，是同業中位數的 {fmt(rel_close, 1)} 倍；以模型 FY2027 營收算 {fmt(ev_now, 1)} 倍 " + TG("Derived") + f"；賣方平均目標價 {fmt(cons, 1)} {UN} " + TG("Interested-party"),
       "<b>放空的主要風險。</b>市場可能把實體 AI、國防採購（非中國供應商）的題材算進去（推論；相關營收未揭露）"]]
t1 = tcard("t1", "表 1", "看空的理由拆成六個命題：模型怎麼設、已公布的數字站在哪一邊？",
           "<b>看空的根本是費用吃掉毛利：基準情境到 FY2032 都不賺錢。</b>能單項改評等的營運輸入只有出貨增速；費用、毛利率、單價換到有利端都仍強力放空。倍數是放空的主要風險。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "出貨、營收、毛利率、費用、增資取自公司 2026 年第三季財報（2026-11-03）與 2025 年報；產能、毛利率框架為公司說法。", "In；PL；Q；Recon；Risk；Val；Sens。")
picks = [("只看樂觀情境", R("w_A", "組合")), ("FY2027 出貨年增取高（70%）", R("lug_B", "高")), ("出貨增速衰減係數取高", R("fade_lu", "高")),
         ("產品毛利率三情境加 4 個百分點", R("pgm_adj", "高")), ("營業費用年增三情境少 4 個百分點", R("oxg_adj", "低")), ("ASP 年降幅取低（6%）", R("asd_B", "低")),
         ("同業倍數取最高的一家", R("ev_med", "高")), ("相對倍數係數取現行值", r_k)]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
assert all(rating(U(x["tp"])) in ("強力放空", "放空", "中立") for x in s.sens_rows)
assert {x["key"] for x in op_fl} <= {"lug_B", "fade_lu"} and op_fl, {x["key"] for x in op_fl}
OPN = {"lug_B": "FY2027 年增 70%", "fade_lu": "衰減係數取高"}
op_txt = "、".join(OPN[x["key"]] for x in op_fl)
op_n = "兩項" if len(op_fl) == 2 else "一項"
neu = [x for x in flips if rating(U(x["tp"])) == "中立"]
assert [x["key"] for x in neu] == ["w_A"]
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>只有「只看樂觀情境」會回到中立；其餘最多改為放空。</b>會改為放空的單項共 {len(flips) - len(neu)} 個，營運面只有出貨增速{op_n}（{op_txt}），其餘是倍數與折現率。距放空邊界 {fmt(dist, 1)} 個百分點（加權目標價到 {fmt(px_up1, 1)} {UN}）。",
          ch1, f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。", "Val!B9；Sens 頁各案。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>Ouster 賣數位 LiDAR 給工業、機器人、智慧基礎設施與國防客戶，2026 前九個月營收年增 {pct(g9, 0)}（含 2 月併入的 StereoLabs）。收盤的企業價值約是未來 12 個月營收的 {fmt(ev_ntm_now, 1)} 倍，同業中位數 {fmt(peer, 2)} 倍；本頁的推論是，這等於相信出貨會快速放大、而且很快轉為賺錢。"
           f"模型認為出貨會長（FY2027 +{pct(lug_b, 0)}），但單價每年降、費用（含股份支付）每年 +{pct(oxg_b, 0)}，基準情境到 FY2032 營業利益率最高只有 {pct(om_maxB, 1)}。"
           f"<b>核心問題：現價要成立，要相信什麼？</b>要相信 Ouster 的倍數會到同業的 {fmt(k_now, 1)} 倍（現在約 {rng} 倍），或出貨年增遠高於模型（圖 1）。") + c0 + t1 + c1

four = [("現金流折現", tp_dcf), ("同業比較（EV ÷ 營收）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（2026-11-21，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對收盤，各在哪裡？",
          f"<b>兩個方法：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 1)} {UN}</b>，各半 {fmt(tp, 1)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 1)} {UN}，約是收盤的 {fmt(cons / s.px2, 1)} 倍。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=300),
          f"目標價是 12 個月後的價值。折現率／股權成本／永續成長／新投資報酬率：{esc(wacc_s)}（只有租賃負債）。同業比較＝同業 EV ÷ 未來 12 個月營收中位數 × FY2028 營收＋FY2027 年底淨現金，相對倍數 1（沒有歷史讀數）。兩法各 50%。", "Val!B9:B11、B31、B40。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}，<b>連樂觀情境也比收盤低 {pct(-U(tpS[0]), 0)}</b>。保守情境的現金流折現是 0（企業價值為負，取 0）。",
           table(["項目"] + SC, [["現金流折現（12 個月後）"] + [fmt(v, 2) for v in dcfS], ["同業比較"] + [fmt(v, 2) for v in cmpS], ["兩法各半"] + [fmt(v, 2) for v in tpS], ["相對收盤"] + [spct(U(v), 0) for v in tpS],
                                 ["FY2026–FY2030 自由現金流合計（百萬美元）"] + [fmt(v, 0) for v in fcfS]]),
           "情境權重 25%／50%／25%；三個情境在出貨年增（70%／50%／25%）、ASP 降幅、毛利率、費用年增不同。", "Val!B4:D7、B16:D16。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
c3, c4 = (c.replace("Sens 頁 D、E 欄", "Sens 頁 E、F 欄") for c in (c3, c4))
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>相對倍數係數要由 1 變成 {fmt(k_need, 1)}（模型現價 {fmt(px, 2)}；收盤 {fmt(s.px2, 2)} 要 {fmt(k_now, 1)}），或 FY2027 出貨年增由 {pct(lug_b, 0)} 變成 {pct(lu_need, 0)}</b>；營業費用年增在搜尋範圍內無解。"
           f"要改為放空，係數要 {fmt(k_up_now, 2)}（收盤；模型現價 {fmt(k_up, 2)}）、或出貨年增 {pct(lu_up, 0)}（只靠壓費用年增，在 −10 到 +4 個百分點的區間內做不到）。",
           table(["要改的那一項", "模型", "現價成立要", "改為放空要"], [["相對倍數係數（同業比較的企業價值部分）", "1", f"{fmt(k_need, 2)}（收盤 {fmt(k_now, 2)}）", f"{fmt(k_up, 2)}（收盤 {fmt(k_up_now, 2)}）"],
                                                                ["FY2027 LiDAR 出貨年增（基準情境）", pct(lug_b, 0), pct(lu_need, 1), pct(lu_up, 1)],
                                                                ["營業費用年增平移（三情境）", "0", esc(ox_need), esc(ox_up)]]),
           f"反解是模型整本重算（Recon 頁），用模型現價 {MDF} 收盤；括號內「收盤」的相對倍數係數是本頁換算（係數與目標價是線性關係）。模型現價已換成 {MD} 收盤，反解與收盤一致。", "Recon!B19:D24；Sens 頁 rel_k 案。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4
pc = lambda arr: [v * 100 for v in arr]
c5 = card("c5", "圖 5", "營業利益率：三個情境，什麼時候開始賺錢？",
          f"<b>只有樂觀情境在 FY2028 轉正；基準情境到 FY2032 仍是 {pct(om[-1], 1)}，保守情境越虧越多。</b>營收基準情境 FY2026 {fmt(rev[3], 0)} → FY2032 {fmt(rev[-1], 0)} 百萬美元，但營業費用每年也 +{pct(oxg_b, 0)}。",
          line_chart(Y[2:], [{"name": nm, "y": pc(a[2:]), "color": col, "label_pts": [1, 7]} for nm, a, col in zip(SC, omS, (C[1], C[0], "#9aa0a6"))], "%", split=1, ymin=-100),
          "FY2025 是實績；FY2026 含前三季實績與第四季指引。FY2023（商譽減損）、FY2024 不畫。", "PL 第 23、61、99 列。")
rows5 = [["營收"] + [fmt(v, 1) for v in rev], ["　年增"] + ["—"] + [pct(v, 0) for v in g[1:]], ["毛利率"] + [pct(v, 1) for v in gmr], ["營業費用"] + [fmt(v, 1) for v in opx],
         ["營業利益"] + [fmt(v, 1) for v in oi], ["　營業利益率"] + [pct(v, 1) for v in om], ["LiDAR 出貨（千顆）"] + ["—", "—"] + [fmt(v, 1) for v in units],
         ["自由現金流"] + ["—"] * 3 + [fmt(v, 1) for v in fcf], ["年末淨現金（不含新增資）"] + ["—"] * 3 + [fmt(v, 0) for v in ncash]]
t5 = tcard("t5", "表 5", "損益與現金流（FY2023–FY2025 實績，FY2026 起基準情境）",
           f"2026 年第三季營業利益 {fmt(q_oi, 1)} 百萬美元；模型第四季 {fmt(q4oi, 1)}。基準情境自由現金流到 FY2032 仍為負，淨現金由 {fmt(ncash[0], 0)} 降到 {fmt(min(ncash), 0)} 百萬美元。",
           table([MU] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(Y)], rows5), "會計年度＝日曆年；FY2023 營業費用含商譽減損 166.7。", "PL!C45:L76。")
sec5 = sec("s5", "5　損益") + c5 + t5
t8 = tcard("t8", "表 8", "模型和公司數字對得上嗎？",
           f"模型 FY2027 營收 {fmt(rev[4], 0)} 比現價隱含的未來 12 個月營收 {fmt(r_ntm, 0)} {"高" if rev[4] > r_ntm else "低"}；毛利率與費用年增都取公司長期框架的上緣；FY2027 出貨 {fmt(units[2], 1)} 千顆，不到公司 2027 年底產能 {fmt(cap27, 0)} 千顆的一半。",
           table(["項目", "模型（基準）", "公司或對照"], rr), "公司指引與長期框架是公司說法（Interested-party）；未來 12 個月營收由資料商共識倍數換算。只作對照。", "Recon!B3:C15。")
sec8 = sec("s8", "6　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}）；模型用 {MDF} 收盤 {fmt(px, 2)}"],
                                         ["最新一季", "已含 2026 年第三季（2026-11-03）；第四季財報預計 2027 年 2–3 月"],
                                         ["收支關卡", f"不通過（基準情境 FY2026–FY2030 自由現金流 {fmt(gate_v, 0)} 百萬美元）；只影響買進評等，對放空沒有作用"]], "", "", "Val；Recon。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>出貨加速</b>：季度出貨年增持續高於約 70%（模型 FY2027 {pct(lug_b, 0)}），評等改為放空。",
    "<b>費用不再跟著長</b>：營業費用（含股份支付）持平、營業利益率提早轉正。",
    "<b>每季可觀察</b>：LiDAR 出貨顆數、產品毛利率、營業費用與股份支付、股數與 ATM 增資、國防與機器人訂單公告。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    "<b>2026 年第四季與全年財報</b>（預計 2027 年 2–3 月）公布後滾入；相機（StereoLabs）營收公司未揭露。",
    f"<b>同業倍數</b>是 {MDF} 的值；國防、機器人相關營收未揭露，無法建模。"], cls="pend")
sec9 = sec("s9", "7　資料狀態") + t9 + inval + pend

banner = (f"<p>Ouster 收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。營收倍數是同業的 {fmt(rel_close, 1)} 倍；模型假設出貨會長、單價會降（今年單價其實是升的），費用跟著長，基準情境到 FY2032 都不賺錢。</p>")
obs = [f"<b>評等：{rate}。</b>現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 1)} {UN}，兩種方法都遠低於收盤；連樂觀情境也只有 {fmt(tpS[0], 1)}。",
       f"<b>為什麼看空：營收會長，利潤跟不上。</b>費用含股份支付每年 +{pct(oxg_b, 0)}，基準情境營業利益率最高 {pct(om_maxB, 1)}；2026 前九個月股份支付就占營收 {pct(sbc_r, 0)}。",
       f"<b>現價要成立，倍數要到同業的 {fmt(k_now, 1)} 倍。</b>現在約 {rng} 倍；就算維持 {MD} 的 {fmt(rel_now, 1)} 倍，目標價也只有 {fmt(tp_k, 1)}。",
       f"<b>放空的主要風險是倍數與出貨。</b>FY2027 出貨年增到 {pct(lu_up, 0)}、或出貨增速放慢得少，評等改為放空；同業倍數就算全用最高的 Ambarella，目標價 {fmt(tp_evh, 1)}，仍是強力放空。最強的反證：今年單價不降反升。",
       "<b>最需要觀察：</b>季度 LiDAR 出貨顆數、營業費用與股份支付、增資與股數、國防與機器人訂單。"]
tiles = [("收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("相對同業倍數", fmt(rel_close, 1), "倍", "EV ÷ 未來 12 個月營收"),
         ("FY2027 出貨年增", pct(lug_b, 0), "", "模型基準"), ("股份支付 ÷ 營收", pct(sbc_r, 0), "", "2026 前九個月"), ("基準最高營業利益率", pct(om_maxB, 1), "", "FY2026–FY2032")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；收盤取自 Yahoo Finance（地圖每週換價檔）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s8", "6 對帳"), ("s9", "7 資料狀態")]
build(s, "Ouster（OUST）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.2", rec=False, navs=navs)
