"""Symbotic（SYM）個股閱讀頁 v2.0。用法：python3 symbotic.py 輸出.html 清單.json（在 company-models 根目錄執行）。
模型 v0.3（2026-12-24 修正同業比較；v0.2 滾入 FY2026 第四季、10-K 與 Walmart 2026-10 新承諾）。圖 1 回答「現價要成立，在手訂單與新訂單要多大」。本頁不改模型任何輸入。"""
import sys
from swp import *

P = "Symbotic"
s = S(P, "physical_ai/symbotic/dist/*Symbotic個股模型_v*.xlsx", "美元", "十億美元", 33.619999, "2026-12-23",
      "Yahoo Finance 日線 SYM（physical_ai/map/data/prices.csv，每週換價 2026-12-24 抓取）")
N, Sx, A, raw, calc = s.N, s.Sx, s.A, s.raw, s.calc
UN, MU = s.un, s.mu
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
U = lambda v: v / s.px2 - 1

tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 9, '加權目標價')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 10, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價（前瞻本益比）", "Val", f"B{A('Val', 11, 'Comparable 目標價')}")
px = N("橫幅", "模型現價（2026-12-23）", "Val", f"B{A('Val', 12, '現價')}")
rate_m = Sx("橫幅", "模型投資建議", "Val", f"B{A('Val', 19, '投資建議')}")
gate = Sx("對帳", "入不敷出判定", "Val", f"B{A('Val', 18, '入不敷出判定')}")
up = calc("橫幅", "上檔空間（收盤）", U(tp), "加權目標價 ÷ 收盤 − 1")
rate = rating(up)
assert gate == "通過" and rate_m == rate and px == s.px2
dist = N("橫幅", "距最近評等邊界（百分點）", "Val", f"B{A('Val', 20, '距最近級距邊界')}")
flip = Sx("橫幅", "翻轉目標價（升一級／降一級）", "Val", f"B{A('Val', 21, '翻轉目標價')}")
dcfS = s.row("表2", "情境現金流折現", "Val", A("Val", 4, "DCF 情境價值"), "BCD", SC)
cmpS = s.row("表2", "情境同業比較", "Val", A("Val", 6, "Comparable（相對倍數調整後"), "BCD", SC)
tpS = s.row("表2", "情境目標價", "Val", A("Val", 7, "各情境目標價"), "BCD", SC)
wacc_s = Sx("估值", "折現率／股權成本／永續成長／RONIC", "Val", f"B{A('Val', 30, 'WACC')}")
pe28 = N("命題", "現價 ÷ 模型 FY2028 每股盈餘", "Val", f"B{A('Val', 33, '現價 ÷ 情境 B FY2028 EPS')}")
pe_tp = N("命題", "加權目標價 ÷ 模型 FY2028 每股盈餘", "Val", f"B{A('Val', 31, '隱含前瞻 P/E')}")
sh_a = N("命題", "A 類普通股（百萬股）", "Val", f"B{A('Val', 36, 'A 類普通股')}")
sh_all = N("命題", "全部普通股（百萬股）", "Val", f"B{A('Val', 38, '全部普通股')}")
a_sh = N("命題", "A 類占全部普通股", "Val", f"B{A('Val', 39, 'A 類占全部普通股')}")
mcap = N("命題", "市值（全部普通股，十億美元）", "Val", f"B{A('Val', 40, '市值（全部普通股')}")
mcap_a = N("命題", "只以 A 類計的市值", "Val", f"B{A('Val', 41, '只以 A 類計的市值')}")
ev = N("命題", "企業價值（十億美元）", "Val", f"B{A('Val', 44, '企業價值')}")
evs = N("命題", "企業價值 ÷ FY2026 營收", "Val", f"B{A('Val', 45, 'EV ÷ FY2026 營收')}")
rpo = N("命題", "在手訂單 RPO（2026-09-26）", "In", f"E{A('In', 11, 'rpo0')}")
r12 = N("命題", "RPO 中 FY2027 認列比例", "In", f"E{A('In', 12, 'r12')}")
nrem = N("命題", "其餘 RPO 認列年數（基準）", "In", f"E{A('In', 14, 'n_rem')}")
o27 = N("命題", "一般新簽 Systems 訂單 FY2027（基準）", "In", f"E{A('In', 17, 'o27_B')}")
emaa = N("命題", "Walmart 新承諾的 Systems 部分（基準）", "In", f"E{A('In', 20, 'emaa_B')}")
o_need = N("圖1", "目標價＝現價所需的一般新簽訂單", "Recon", f"C{A('Recon', 16, '目標價＝現價')}")
o_up = N("圖1", "升一級所需的一般新簽訂單", "Recon", f"C{A('Recon', 17, '升一級邊界')}")
g_need = Sx("圖1", "目標價＝現價所需的 Systems 毛利率", "Recon", f"C{A('Recon', 18, '目標價＝現價')}")
g_up = N("圖1", "升一級所需的 Systems 毛利率", "Recon", f"C{A('Recon', 19, '升一級邊界')}")
b_need = Sx("圖1", "目標價＝現價所需的 β", "Recon", f"C{A('Recon', 20, '目標價＝現價')}")
cons = N("估值", "賣方平均目標價（10-22，財報前）", "Recon", f"C{A('Recon', 11, '加權目標價 vs 賣方平均')}")
rem32 = N("命題", "FY2032 年末既有 Systems backlog 剩餘", "Recon", f"B{A('Recon', 8, 'FY2032 年末既有 Systems backlog')}")
bk_sh = N("命題", "FY2027–FY2032 累計營收中既有 backlog 占比", "Recon", f"B{A('Recon', 9, 'FY2027–FY2032 累計營收')}")
import re
wmt_m = re.search(r"占營收 ([\d.]+)%、占應收 ([\d.]+)%", str(raw("Risk", "A3")))
wmt_rev = reg(P, "命題", "Walmart 占 FY2026 營收", float(wmt_m.group(1)) / 100, "Risk!A3（文字）")
wmt_ar = reg(P, "命題", "Walmart 占應收", float(wmt_m.group(2)) / 100, "Risk!A3（文字）")
wmt_txt = pct(wmt_rev, 1)
assert wmt_txt == "86.7%"
assert True and "SEC 執法處" in str(raw("Risk", "A4"))
gms_b = N("命題", "Systems 毛利率 FY2029 目標（基準）", "In", f"E{s.find('In', 'gms_B')}")

Y = [f"FY{y}" for y in range(2023, 2033)]
COLS = "CDEFGHIJKL"
rev = s.row("命題", "營收（基準）", "PL", A("PL", 59, "營收（合併）"), COLS, Y)
gmr = s.row("命題", "毛利率（基準）", "PL", A("PL", 65, "毛利率"), COLS, Y)
oi = s.row("命題", "營業利益（基準）", "PL", A("PL", 67, "營業利益"), COLS, Y)
om = s.row("命題", "營業利益率（基準）", "PL", A("PL", 68, "營業利益率"), COLS, Y)
fcf = s.row("命題", "自由現金流（基準）", "PL", A("PL", 86, "自由現金流扣股利"), COLS, Y)
sysr = s.row("命題", "Systems 營收（基準）", "PL", A("PL", 54, "Systems 營收"), COLS, Y)
g = [None] + [calc("命題", f"營收年增 {y}", rev[i] / rev[i - 1] - 1, "PL 營收 ÷ 前一年 − 1") for i, y in enumerate(Y) if i > 0]
sbc26 = N("命題", "FY2026 股權報酬", "Hist", f"F{A('Hist', 29, '股權報酬')}")
fcf26 = N("命題", "FY2026 自由現金流", "Hist", f"F{A('Hist', 27, '自由現金流')}")
gm26 = N("命題", "FY2026 Systems 毛利率", "Hist", f"F{A('Hist', 34, 'Systems 毛利率')}")
ocf26 = N("命題", "FY2026 營業現金流", "Hist", f"F{A('Hist', 25, '營業現金流')}")
ni26 = N("命題", "FY2026 稅後淨利（含非控制權益）", "Hist", f"F{A('Hist', 21, '稅後淨利')}")
da26 = N("命題", "FY2026 折舊攤銷", "Hist", f"F{A('Hist', 28, '折舊攤銷')}")
wc26 = calc("命題", "FY2026 營業現金流中來自營運資金與其他", ocf26 - ni26 - sbc26 - da26, "Hist!F25 − F21 − F29 − F28")
gm24 = N("命題", "FY2024 Systems 毛利率", "Hist", f"C{A('Hist', 34, 'Systems 毛利率')}")
q4r = N("證據", "FY2026 第四季營收", "Recon", f"B{A('Recon', 3, '第 4 季 FY2026 營收')}"); q4g = N("證據", "FY2026 第四季營收指引中點", "Recon", "C3")
g1 = N("證據", "FY2027 第一季營收指引 × 4", "Recon", f"C{A('Recon', 6, 'FY2027 Q1 營收指引')}")

# 終值年：FY2032 營收下降是 Walmart 新承諾 4 年認列完畢；本頁粗算改用 FY2031 NOPAT 當終值基礎（只算基準情境）
A("DCF", 46, "NOPAT"); A("DCF", 59, "終值現值"); A("DCF", 64, "股權價值"); A("DCF", 66, "DCF 情境價值推到 12 個月後")
n31 = N("表4", "NOPAT FY2031（基準）", "DCF", "F46"); n32 = N("表4", "NOPAT FY2032（基準）", "DCF", "G46")
tvpv = N("表4", "終值現值（基準）", "DCF", "B59"); eqv = N("表4", "股權價值（基準）", "DCF", "B64"); dcfb = N("表4", "現金流折現（基準，12 個月後）", "DCF", "B66")
assert abs(dcfb - dcfS[1]) < 1e-9
dcfb_alt = calc("表4", "現金流折現（基準，終值改用 FY2031）", dcfb * (eqv + tvpv * (n31 / n32 - 1)) / eqv, "DCF!B66 ×（B64 ＋ B59 ×（F46 ÷ G46 − 1））÷ B64")
tpb_alt = calc("表4", "基準情境目標價（終值改用 FY2031）", 0.5 * dcfb_alt + 0.5 * cmpS[1], "0.5 × 上一列 ＋ 0.5 × Val!C6")
tp_alt = calc("表4", "加權目標價（只換基準情境的終值年）", tp + 0.5 * (tpb_alt - tpS[1]), "Val!B9 ＋ 情境權重 50% ×（上一列 − Val!C7）")

s.sens()
R = lambda key, side: next(x["r"] for x in s.sens_rows if x["key"] == key and x["side"] == side)
byr = {x["r"]: x for x in s.sens_rows}
tp_A = byr[R("w_A", "組合")]["tp"]
tp_n5 = byr[R("n_rem", "低")]["tp"]
tp_gm = byr[R("gms_B", "高")]["tp"]
tp_o = byr[R("o27_B", "高")]["tp"]
tp_wt = byr[R("wmt_tail", "高")]["tp"]
for nm, v in (("只看樂觀情境", tp_A), ("RPO 5 年認列", tp_n5), ("終值改用 FY2031", tp_alt)):
    calc("圖1", f"{nm} 相對收盤", U(v), "該值 ÷ 收盤 − 1")
ways = [("現金流折現", tp_dcf), ("同業比較（前瞻本益比）", tp_cmp), ("模型目標價（兩法各半）", tp), ("基準情境終值改用 FY2031（本頁粗算）", tp_alt),
        ("一般新簽訂單取高", tp_o), ("Systems 毛利率取高", tp_gm), ("其餘在手訂單 5 年認列完", tp_n5), ("只看樂觀情境", tp_A)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現價要成立，Symbotic 的訂單要多大？",
          f"<b>大到不像同一家公司。</b>模型最寬鬆的單項換法（只看樂觀情境）每股 {fmt(tp_A, 1)} {UN}，仍比收盤 {fmt(s.px2, 2)} 低 {pct(-U(tp_A), 0)}。"
          f"整本反解：FY2027 一般新簽 Systems 訂單（不含 Walmart 新承諾）要由基準 {fmt(o27, 1)} 變成 {fmt(o_need, 1)} 十億美元；Systems 毛利率在 10%～60% 內找不到能讓目標價等於現價的值。",
          hbar_chart(ways, UN, colors=[RCOL[rating(U(v))] for _, v in ways], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=300),
          f"長條顏色＝該算法照評等規則的評等。每一列是模型改一項輸入後整本重算的加權目標價；「終值改用 FY2031」是本頁粗算：FY2032 營收下降是 Walmart 新承諾 4 年認列完畢造成的，改用 FY2031 稅後營業利益當終值基礎、只算基準情境。反解見表 4。",
          "Val!B9:B11；Sens 頁 w_A、n_rem、gms_B、o27_B 案；Recon!C16:C20；DCF!B59:B66、F46:G46。")

T1 = [["在手訂單很大，但轉成營收很慢",
       f"RPO {fmt(rpo, 1)} 十億美元，FY2027 認列 {pct(r12, 0)}，其餘 {fmt(nrem, 0)} 年平均認列；FY2032 年末仍剩 {fmt(rem32, 1)}",
       f"公司揭露 RPO 約 {pct(r12, 0)} 於 FY2027 認列（10-K） " + TG("Verified") + f"；FY2027 第一季營收指引 × 4 約 {fmt(g1, 2)}，模型 FY2027 {fmt(rev[4], 2)} " + TG("Interested-party"),
       f"站在模型這邊。<b>看空的核心</b>：現價像是把 RPO 當成近期營收（本頁推論），模型認為 FY2027–FY2032 只有約 {pct(bk_sh, 0)} 的營收來自既有訂單；認列年數本身是 " + TG("Assumed")],
      ["Walmart 新承諾讓訂單再增加，但仍是同一個客戶",
       f"Walmart 新承諾的 Systems 部分 {fmt(emaa, 2)} 十億美元計入 FY2027 新簽、自 FY2028 起 4 年認列",
       f"Walmart 占 FY2026 營收 {pct(wmt_rev, 1)}、占應收 {pct(wmt_ar, 1)}（10-K） " + TG("Verified") + "；新承諾金額是公司公告 " + TG("Interested-party"),
       f"支持看空的風險面。Walmart 停止新簽約的尾端案目標價 {fmt(tp_wt, 1)} {UN}"],
      ["毛利率會改善，但仍是工程專案的水準",
       f"Systems 毛利率 FY2026 {pct(gm26, 1)} → FY2029 {pct(gms_b, 0)}；營業利益率 FY2029 {pct(om[6], 1)}",
       f"Systems 毛利率 FY2024 {pct(gm24, 1)}、FY2026 {pct(gm26, 1)}（由財報毛利與營收換算） " + TG("Derived"),
       f"站在模型這邊。要改為放空，FY2029 Systems 毛利率要到 {pct(g_up, 1)}"],
      ["市場給的倍數",
       f"同業前瞻本益比中位數（AutoStore、Daifuku、KION、極智嘉、Kardex）× 目標日後 12 個月每股盈餘（FY2028 約四分之三、FY2029 約四分之一）；目標價隱含 {fmt(pe_tp, 0)} 倍",
       f"現價是模型 FY2028 每股盈餘的 {fmt(pe28, 0)} 倍；企業價值是 FY2026 營收的 {fmt(evs, 1)} 倍 " + TG("Derived"),
       f"倍數是放空的主要風險：市場給的是成長股倍數。注意 A 類只占全部普通股 {pct(a_sh, 0)}，只用 A 類算市值會低估成 {fmt(mcap_a, 1)} 十億美元"],
      ["會計與治理風險",
       "不建模",
       "2026-11 收到 SEC 執法處自願提供文件請求（系統部署時程與揭露）；FY2025 內部控制有重大缺失（10-K） " + TG("Verified"),
       "對放空有利的尾端風險，結果無法量化"]]
t1 = tcard("t1", "表 1", "看空的理由拆成五個命題：模型怎麼設、已公布的數字站在哪一邊？",
           "<b>看空的是轉換速度與價格，不是訂單。</b>前三項有已公布的數字支持；第四項（倍數）是放空的主要風險；第五項是無法量化的尾端風險。",
           table(["命題", "模型怎麼設", "已公布的證據", "判讀"], T1, num_from=9),
           "RPO、營收、毛利率、客戶集中取自 FY2026 10-K 與 2026-11-23 第四季財報；Walmart 新承諾取自 2026-10-29 的 8-K。", "In；PL；Hist；Recon；Risk；Val。")
picks = [("只看樂觀情境", R("w_A", "組合")), ("其餘在手訂單 5 年認列完", R("n_rem", "低")), ("其餘在手訂單 10 年認列完", R("n_rem", "高")),
         ("一般新簽訂單取高", R("o27_B", "高")), ("Systems 毛利率取高", R("gms_B", "高")), ("新訂單 3 年認列完", R("L_new", "低")),
         ("營業費用年增取低", R("g_opx", "低")), ("Walmart 停止新簽約", R("wmt_tail", "高"))]
cases, rates, flips, up_fl, ch1 = fig1(s, tp, rate, picks)
op_fl = [x for x in flips if not x["val"]]
assert all(rating(U(x["tp"])) in ("強力放空", "放空") for x in s.sens_rows)
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>沒有一個換法讓它回到中立。</b>會改為放空的只有 {len(flips)} 個（只看樂觀情境 {fmt(tp_A, 1)}；其餘訂單 5 年認列完是 {fmt(tp_n5, 1)}，{rating(U(tp_n5))}，就在界線旁）；要改為放空，加權目標價要到 {esc(flip.split('／')[0])} {UN}。",
          ch1, f"每一列是模型改一項輸入後整本重算的加權目標價（長條顏色＝照評等規則的評等，用收盤 {fmt(s.px2, 2)} {UN} 算）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。", "Val!B9、B21；Sens 頁各案。")
sec1 = sec("s1", "1　命題與核心問題",
           f"<b>命題：</b>Symbotic 幫 Walmart 等零售商蓋自動化配送中心，在手訂單 {fmt(rpo, 1)} 十億美元，10 月又拿到 Walmart 新承諾。收盤的企業價值是 FY2026 營收的 {fmt(evs, 1)} 倍，股價是模型 FY2028 每股盈餘的 {fmt(pe28, 0)} 倍；本頁的推論是，這等於相信訂單很快變成高利潤的營收。"
           f"模型認為兩件事都慢：FY2027 只認列 RPO 的 {pct(r12, 0)}，Systems 毛利率只到 {pct(gms_b, 0)} 左右，而且約九成營收來自 Walmart。"
           f"<b>核心問題：現價要成立，訂單要多大？</b>答案是一般新簽訂單要是模型的 {fmt(o_need / o27, 0)} 倍（圖 1）。") + c0 + t1 + c1

four = [("現金流折現", tp_dcf), ("同業比較（前瞻本益比）", tp_cmp), ("兩法各半（主要目標價）", tp), ("賣方平均（10-22，財報前，只作對照）", cons)]
c2 = card("c2", "圖 2", "四個目標價對收盤，各在哪裡？",
          f"<b>兩個方法{'幾乎一樣' if abs(tp_dcf / tp_cmp - 1) < 0.1 else ''}：現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 1)} {UN}</b>，各半 {fmt(tp, 1)}（{spct(up)}，{rate}）。賣方平均 {fmt(cons, 1)} {UN}，約是收盤的 {fmt(cons / s.px2, 1)} 倍。",
          hbar_chart(four, UN, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(s.px2, f"收盤 {fmt(s.px2, 2)}"), ml=300),
          f"目標價是 12 個月後的價值。折現率／股權成本／永續成長／新投資報酬率：{esc(wacc_s)}（無借款）。同業比較用 5 家同業前瞻本益比中位數，相對倍數 1（沒有歷史讀數）。兩法各 50%。", "Val!B9:B11、B30；Recon!C11。")
t2 = tcard("t2", "表 2", "三個情境的目標價差多少？",
           f"樂觀 {fmt(tpS[0], 1)}、基準 {fmt(tpS[1], 1)}、保守 {fmt(tpS[2], 1)} {UN}，<b>連樂觀情境也比收盤低 {pct(-U(tpS[0]), 0)}</b>。",
           table(["項目"] + SC, [["現金流折現（12 個月後）"] + [fmt(v, 2) for v in dcfS], ["同業比較"] + [fmt(v, 2) for v in cmpS], ["兩法各半"] + [fmt(v, 2) for v in tpS], ["相對收盤"] + [spct(U(v), 0) for v in tpS]]),
           "情境權重 25%／50%／25%；三個情境在新訂單速度、Walmart 門市後場、Systems 毛利率不同。", "Val!B4:D7。")
sec2 = sec("s2", "2　估值") + c2 + t2
c3, c4, op, vp = tornado_cards(s)
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"<b>一般新簽 Systems 訂單 FY2027 要由 {fmt(o27, 1)} 變成 {fmt(o_need, 1)} 十億美元</b>（整本重算）；Systems 毛利率、β 在搜尋範圍內都無解。要改為放空，新訂單要 {fmt(o_up, 1)}、或毛利率 {pct(g_up, 1)}。"
           f"基準情境終值改用 FY2031（避開 Walmart 新承諾認列完畢的落差），加權目標價約 {fmt(tp_alt, 1)} {UN}（{spct(U(tp_alt))}），評等不變。",
           table(["要改的那一項", "模型", "現價成立要", "改為放空要"], [["FY2027 一般新簽 Systems 訂單（十億美元）", fmt(o27, 1), fmt(o_need, 1), fmt(o_up, 1)],
                                                                ["Systems 毛利率 FY2029", pct(gms_b, 0), esc(g_need), pct(g_up, 1)], ["β", fmt(N("表4", "β（基準）", "Recon", "D20"), 2), esc(b_need), esc(b_need)]]),
           "反解是模型整本重算（Recon 頁）；終值改年是本頁粗算，只換基準情境。", "Recon!B16:D21；DCF 頁。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4
c5 = card("c5", "圖 5", "營收與利潤率：訂單怎麼變成損益？",
          f"<b>營收 FY2026 {fmt(rev[3], 2)} → FY2031 {fmt(rev[8], 2)} 十億美元，營業利益率最高約 {pct(max(om), 0)}。</b>FY2032 營收下降，是 Walmart 新承諾 4 年認列完畢、一般新訂單補不上。",
          line_chart(Y, [{"name": "營收（十億美元）", "y": rev, "color": C[0], "label_pts": [0, 3, 8, 9]}], MU, split=3),
          "FY2023–FY2026 是實績。", "PL 第 59、68 列（情境 B）。")
rows5 = [["營收"] + [fmt(v, 2) for v in rev], ["　年增"] + ["—"] + [pct(v, 0) for v in g[1:]], ["Systems 營收"] + [fmt(v, 2) for v in sysr], ["毛利率"] + [pct(v, 1) for v in gmr],
         ["營業利益"] + [fmt(v, 3) for v in oi], ["　營業利益率"] + [pct(v, 1) for v in om], ["自由現金流"] + [fmt(v, 3) for v in fcf]]
t5 = tcard("t5", "表 5", "損益與現金流（FY2023–FY2026 實績，FY2027 起基準情境）",
           f"FY2026 自由現金流 {fmt(fcf26, 3)} 十億美元；營業現金流 {fmt(ocf26, 3)} 裡有 {fmt(wc26, 3)} 來自營運資金變動與其他非現金項目，稅後淨利只有 {fmt(ni26, 3)}。",
           table([MU] + [y + ("" if i < 4 else " 預估") for i, y in enumerate(Y)], rows5), "會計年度至 9 月最後一個週六。", "PL!C54:L86；Hist!F27:F29。")
sec5 = sec("s5", "5　損益") + c5 + t5
rr = [["FY2026 第四季營收（實績對指引中點）", fmt(q4r, 3), fmt(q4g, 3)], ["FY2027 營收（模型對第一季指引 × 4）", fmt(rev[4], 2), fmt(g1, 2)],
      ["FY2027 營收（模型對 RPO × FY2027 認列比例）", fmt(N("表8", "FY2027 營收 模型", "Recon", "B7"), 2), fmt(N("表8", "RPO × 認列比例", "Recon", "C7"), 2)]]
A("Recon", 7, "FY2027 營收 vs RPO")
t8 = tcard("t8", "表 8", "模型和公司數字對得上嗎？",
           "第四季營收略高於指引；FY2027 模型營收比第一季指引年化高，比 RPO × 16% 低（模型的 Systems 占比與軟體服務另計）。",
           table(["項目", "模型或實績", "對照"], rr), "公司指引、RPO 認列比例取自 2026-11-23 第四季財報與 10-K。只作對照。", "Recon!B3:C7。")
sec8 = sec("s8", "6　對帳") + t8
t9, bad = checks_card(s, "t9", "表 9", [["本頁用的現價", f"{s.px2_date} 收盤 {fmt(s.px2, 2)}（{spct(up)}，{rate}；與模型相同）"], ["最新一季", "已含 FY2026 第四季（2026-11-23）與 Walmart 新承諾（2026-10-29）"],
                                         ["股數口徑", f"A 類 {fmt(sh_a, 1)} 百萬股＋V 類，全部 {fmt(sh_all, 1)} 百萬股；估值用全部股數"]], "", "", "Val；Recon。")
inval = box(f"什麼情況會推翻「{rate}」（可觀察）", [
    f"<b>新訂單大幅加速</b>：每季 RPO 增加加上認列營收（隱含新簽訂單）一年超過約 {fmt(o_up, 0)} 十億美元（不含 Walmart 新承諾），評等改為放空；要到中立需要更多。",
    f"<b>毛利率跳升</b>：Systems 毛利率持續高於 {pct(g_up, 0)}。",
    "<b>每季可觀察</b>：RPO 與「未來 12 個月認列」比例、Systems 毛利率、Walmart 以外的新客戶、SEC 調查進度。"])
pend = box("之後要滾進模型的事項（本頁沒有改模型）", [
    "<b>終值年</b>：FY2032 營收下降是 Walmart 新承諾 4 年認列完畢造成的；之後版本可考慮把終值基礎改成穩定年度（本頁粗算評等不變）。",
    "<b>Walmart 新承諾的開工時程</b>公司未揭露；FY2026 年末運作中系統數未找到。", "<b>同業前瞻本益比</b>是 2026-12-23 的值（每週重算換成同日收盤）。"], cls="pend")
sec9 = sec("s9", "7　資料狀態") + t9 + inval + pend

banner = (f"<p>Symbotic 收盤 {fmt(s.px2, 2)} {UN}，模型加權目標價 <b>{fmt(tp, 1)} {UN}（{spct(up)}）</b>，{rate}。現價像是把 {fmt(rpo, 0)} 十億美元的在手訂單當成近期營收（推論）；模型認為它轉換很慢、毛利率不高，而且約九成來自 Walmart。</p>")
obs = [f"<b>評等：{rate}。</b>現金流折現 {fmt(tp_dcf, 1)}、同業比較 {fmt(tp_cmp, 1)} {UN}，兩種方法都遠低於收盤；連樂觀情境也只有 {fmt(tpS[0], 1)}。",
       f"<b>為什麼看空：訂單轉成營收很慢。</b>FY2027 只認列在手訂單的 {pct(r12, 0)}；現價要成立，一般新簽訂單要是模型的 {fmt(o_need / o27, 0)} 倍。",
       f"<b>毛利率不像軟體股。</b>Systems 毛利率 FY2026 {pct(gm26, 0)}，模型 FY2029 到 {pct(gms_b, 0)}；股價卻是模型 FY2028 每股盈餘的 {fmt(pe28, 0)} 倍。",
       f"<b>最能動搖評等的是訂單轉換速度。</b>在手訂單改成 5 年認列完，目標價到 {fmt(tp_n5, 1)}（{spct(U(tp_n5), 1)}），就在強力放空與放空的界線上；Walmart 再加碼或新客戶加速也可能推過界線。",
       "<b>最需要觀察：</b>每季 RPO 與未來 12 個月認列比例、Systems 毛利率、Walmart 以外的新客戶。"]
tiles = [("收盤", fmt(s.px2, 2), UN, s.px2_date), ("加權目標價", fmt(tp, 1), UN, f"上檔 {spct(up)}"), ("在手訂單", fmt(rpo, 1), "十億美元", "2026-09-26"),
         ("FY2027 認列", pct(r12, 0), "", "占在手訂單"), ("Walmart 占營收", wmt_txt, "", "FY2026"), ("企業價值 ÷ 營收", fmt(evs, 1), "倍", "FY2026")]
foot = (f"資料：{s.wb.rel}（個股模型計算程式的輸出）；收盤取自 Yahoo Finance（地圖每週換價檔）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除。本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果。")
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s8", "6 對帳"), ("s9", "7 資料狀態")]
build(s, "Symbotic（SYM）個股閱讀頁", rate, banner, tiles, obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec8 + sec9, foot, sys.argv[1], sys.argv[2], ver="v2.0", rec=False, navs=navs)
