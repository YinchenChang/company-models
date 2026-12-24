"""Tesla 個股閱讀頁 v1.0（從底層資料重做；重點優先、明細收合）。
資料：company-models physical_ai/tesla/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法：python3 tesla.py 輸出.html 清單.json"""
import sys, re
import lib
from stocklib import *

P = "Tesla"
wb = WB(P, "physical_ai/tesla/dist/*Tesla個股模型_v*.xlsx")
N, S = wb.n, wb.s
SC = ["樂觀（A）", "基準（B）", "保守（C）"]
YC = list("CDEFGHIJKLM")                      # PL、Optimus 頁：C..M＝FY2025..FY2035
YRS = [f"FY{y}" for y in range(2025, 2036)]


def row(fig, label, sheet, r, cols=YC, names=YRS):
    return [N(fig, f"{label} {names[i]}", sheet, f"{c}{r}") for i, c in enumerate(cols)]


def calc(fig, label, v, how):
    return reg(P, fig, label, v, "本頁計算：" + how)


B = lambda v, d=1: fmt(v / 1000, d)           # 百萬美元 → 十億美元
rspan = lambda r: f'<span style="color:{RCOL[r]};font-weight:650">{r}</span>'

# ───────── 基本數字 ─────────
px = N("橫幅", "股價", "Val", "C12")
px_date = re.search(r"(\d{4}-\d{2}-\d{2})", S("橫幅", "股價日", "README", "B16")).group(1)
tp = N("橫幅", "加權目標價", "Val", "C11")
import csv as _csv, os as _os   # 每週換價（2026-12-18 起）：模型現價＝markets/prices/closes_latest.csv 的 TSLA 時，不再標「逾期」
_lp = {r_[0]: (float(r_[3]), r_[2]) for r_ in _csv.reader(open(_os.path.join(_os.path.dirname(_os.path.abspath(__file__)), "..", "..", "..", "markets", "prices", "closes_latest.csv"), encoding="utf-8")) if r_ and r_[0] != "symbol"}
SAMEPX = "TSLA" in _lp and _lp["TSLA"][1] == px_date and abs(_lp["TSLA"][0] - px) < 1e-6
up = N("橫幅", "上檔空間", "Val", "C13")
rate = S("橫幅", "投資建議", "Val", "C17")
assert rate == rating(up) == S("橫幅", "估值評等", "Val", "C14")
tp_dcf = N("估值", "DCF 目標價（情境加權）", "Val", "C9")
tp_sotp = N("估值", "分部加總目標價（情境加權）", "Val", "C10")
tp_cons = N("估值", "市場共識目標價", "Recon", "C4")
cons_date = re.search(r"(\d{4}-\d{2}-\d{2})", S("估值", "共識日期", "README", "B20")).group(1)
dcfS = [N("估值", f"DCF {s}", "Val", f"{c}4") for s, c in zip(SC, "CDE")]
sotpS = [N("估值", f"分部加總 {s}", "Val", f"{c}5") for s, c in zip(SC, "CDE")]
wS = [N("估值", f"情境權重 {s}", "Val", f"{c}6") for s, c in zip(SC, "CDE")]
tpS = [N("估值", f"情境目標價 {s}", "Val", f"{c}7") for s, c in zip(SC, "CDE")]
gate = [N("收支", f"FY2026–FY2030 自由現金流合計 {s}", "Val", f"{c}15") for s, c in zip(SC, "CDE")]
gate_res = S("收支", "收支關卡判定", "Val", "D16")
assert gate_res == "不通過" and gate[1] < 0
tp_upg = N("橫幅", "升一級所需目標價", "Val", "C20")
netcash = N("收支", "評價日淨現金與投資", "Val", "C33")
mcap = N("反向", "股權市值（股價 × 稀釋股數）", "DCF", "C6")
shares = N("反向", "評價股數", "SOTP", "D20")
ver = re.search(r"v[\d.]+", S("資料狀態", "模型標題", "README", "A1")).group(0)
status = S("資料狀態", "模型狀態", "README", "B13")
U = lambda v: v / px - 1
assert abs(tp_upg - px * 0.5) < 0.01          # 升一級＝強力放空 → 放空，邊界是現價的一半

# ───────── 1 命題與核心問題 ─────────
opt_lo = N("圖1", "Optimus 份額 ×0.25 的加權目標價", "Sens", "D15"); opt_hi = N("圖1", "Optimus 份額 ×2 的加權目標價", "Sens", "E15")
fsd_lo = N("圖1", "FSD 營收 ×0.6 的加權目標價", "Sens", "D13"); fsd_hi = N("圖1", "FSD 營收 ×1.4 的加權目標價", "Sens", "E13")
rt_lo = N("圖1", "Robotaxi 營收 ×0.5 的加權目標價", "Sens", "D14"); rt_hi = N("圖1", "Robotaxi 營收 ×1.5 的加權目標價", "Sens", "E14")
cases = [
    ("模型目標價（三情境加權）", tp),
    ("量：Optimus 市占加倍", opt_hi),
    ("量：FSD 營收多四成", fsd_hi),
    ("量：Robotaxi 營收多五成", rt_hi),
    ("量：Optimus 市占只剩四分之一", opt_lo),
    ("只看樂觀情境", tpS[0]),
    ("樂觀情境、只用分部加總（算過的最高值）", sotpS[0]),
]
c_up = [calc("圖1", f"{nm} 上檔", U(v), "目標價 ÷ Val!C12 − 1") for nm, v in cases]
c_rate = [rating(u) for u in c_up]
c_rows = [[esc(nm), fmt(v, 1), spct(u), rspan(r)] for (nm, v), u, r in zip(cases, c_up, c_rate)]
hi_all = N("圖1", "情境與方法區間最高", "Val", "C27")
assert abs(hi_all - sotpS[0]) < 1e-9
# 敏感度表每一列的評等
sens_rates = [wb.raw("Sens", f"{c}{r}") for r in range(5, 39) for c in "HI"]
sens_rates = [x for x in sens_rates if isinstance(x, str) and x]
assert sens_rates and all(x == "強力放空" for x in sens_rates), set(sens_rates)
n_sens = calc("圖1", "敏感度表有評等的格數", float(len(sens_rates)), "Sens!H5:I38 非空格數")
c1 = card("c1", "圖 1b", "把 Robotaxi、Optimus、FSD 的「量」調高，評等會變嗎？",
          f"不會。Optimus 市占加倍，目標價 {fmt(opt_hi, 0)} 美元；FSD 營收多四成，{fmt(fsd_hi, 0)} 美元；只看樂觀情境也只有 {fmt(tpS[0], 0)} 美元（比現價低 {pct(-c_up[5], 0)}）。<b>敏感度表 {fmt(n_sens, 0)} 個單項案例全部低於升一級所需的 {fmt(tp_upg, 0)} 美元</b>（最高 {fmt(opt_hi, 0)}）。唯一超過的是「樂觀情境、只用分部加總」的 {fmt(sotpS[0], 0)} 美元，那時評等升一級到放空，仍比現價低 {pct(-c_up[6], 0)}。",
          hbar_chart(cases, "美元", colors=[RCOL[r] for r in c_rate], ref=(px, f"現價 {fmt(px, 0)}"), ml=320) +
          fold(table(["讀法", "目標價（美元）", "相對現價", "照評等規則"], c_rows), "展開各讀法的目標價與評等"),
          f"標「量」的四列是模型換掉該項輸入後重算的加權目標價（敏感度表共 {fmt(n_sens, 0)} 格有評等，全部是強力放空）；最後兩列是模型內單一情境的值，不是重算。Optimus 市占加倍的案例在基準情境 2032–2034 年碰到 100% 上限，不是完整的加倍。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。Robotaxi 營收的倍數只動現金流折現那一半，分部加總裡的 Robotaxi 價值不跟著動。Tesla 的「量」是車隊、機器人台數與訂閱數，不是資料中心 GW。",
          "Val!C7、C5、C11、C12、C20、C27；Sens!D13:E15、H5:I38。")

seg_keys = [("車輛業務（不含 FSD、Robotaxi）", 5), ("FSD", 8), ("能源與服務", 10), ("Optimus", 13)]
segB = [N("命題", f"2035 年價值 {nm}（基準）", "SOTP", f"D{r}") for nm, r in seg_keys]
tot35 = N("命題", "2035 年價值合計（不含 Robotaxi，基準）", "SOTP", "D14")
sh_fsd = calc("命題", "FSD 占 2035 年價值", segB[1] / tot35, "SOTP!D8 ÷ SOTP!D14")
sh_opt = calc("命題", "Optimus 占 2035 年價值", segB[3] / tot35, "SOTP!D13 ÷ SOTP!D14")
rtv = [N("命題", f"Robotaxi 分部價值現值 {s}", "SOTP", f"{c}16") for s, c in zip(SC, "CDE")]
need_px = N("反向", "支持現價所需 Robotaxi 價值增加（十億美元）", "Recon", "C15")
need_up = N("反向", "升一級所需 Robotaxi 價值增加（十億美元）", "Recon", "C16")
rt_share = N("命題", "Robotaxi 分部價值占加權目標價", "Val", "C25")
min_fcf = N("收支", "基準情境最低單年自由現金流", "Val", "C32")
props = table(["模型問的三件事", "模型現在的答案", "判讀"], num_from=9, rows=[
    ["Tesla 的價值有多少來自 FSD、Robotaxi、Optimus，而不是汽車與能源本業",
     f"分部加總法（基準情境）2035 年價值 {B(tot35, 0)} 十億美元：FSD 占 {pct(sh_fsd)}、Optimus 占 {pct(sh_opt)}；Robotaxi 另計，現值 {B(rtv[1], 1)} 十億美元（樂觀 {B(rtv[0], 0)}、保守 {B(rtv[2], 1)}）",
     "分部加總的價值約七成來自 FSD 與 Optimus，兩條路徑都以假設為主。Robotaxi 在基準情境幾乎沒有價值，占加權目標價 " + pct(rt_share) + "（來自樂觀情境）"],
    ["現在的股價需要什麼才撐得住",
     f"Robotaxi 的價值要比模型多 {fmt(need_px, 0)} 十億美元，目標價才等於現價；升一級（到放空）也要多 {fmt(need_up, 0)} 十億美元",
     f"所需的數字比現在整家公司的市值（{B(mcap, 0)} 十億美元）還大，見表 3"],
    ["這幾年的現金夠不夠",
     f"2026–2030 年自由現金流合計 {B(gate[1], 1)} 十億美元（樂觀 {B(gate[0], 1)}、保守 {B(gate[2], 1)}）；手上淨現金與投資 {B(netcash, 1)} 十億美元",
     "三個情境都是淨流出，收支關卡不通過。基準情境的流出超過手上的淨現金"],
])
mcap_b = calc("圖1", "股權市值（十億美元）", mcap / 1000, "DCF!C6 ÷ 1000")
need_x = calc("圖1", "現價成立所需增加的 Robotaxi 價值 ÷ 市值", need_px / mcap_b, "Recon!C15 ÷（DCF!C6 ÷ 1000）")
rt_b = [calc("圖1", f"Robotaxi 分部價值現值 {s}（十億美元）", v / 1000, "SOTP 第 16 列 ÷ 1000") for s, v in zip(SC, rtv)]
ways0 = [("模型給 Robotaxi 的價值：基準情境", rt_b[1]), ("模型給 Robotaxi 的價值：樂觀情境", rt_b[0]), ("升一級（到放空）要多加的價值", need_up), ("現價成立要多加的價值", need_px), ("對照：現在整家公司的市值", mcap_b)]
c0 = card("c0", "圖 1｜本頁最重要的一張", "股價要成立，Robotaxi 得值多少？",
          f"<b>要比模型多 {fmt(need_px, 0)} 十億美元，是現在整家公司市值的 {fmt(need_x, 1)} 倍；模型樂觀情境只給 {fmt(rt_b[0], 0)}。</b>看空的理由：模型把汽車與能源本業、FSD、Optimus 與 Robotaxi 全部算進去，是每股 {fmt(tp, 0)} 美元（現金流折現 {fmt(tp_dcf, 0)}、分部加總 {fmt(tp_sotp, 0)}），現價 {fmt(px, 0)} 美元其餘的部分要靠 Robotaxi 或更大的 FSD、Optimus 來填，而模型逐年算成本後，Robotaxi 在基準情境接近零。",
          hbar_chart(ways0, "十億美元", colors=["#9aa0a6", "#9aa0a6", RCOL["放空"], "#191919", "#8e44ad"], ml=320),
          "「要多加的價值」＝其他輸入不變，三個情境的 Robotaxi 分部價值各加同一金額，反解加權目標價等於現價（或升一級邊界）時的金額，取自模型對帳頁。這是把全部差距都歸給 Robotaxi 的讀法；差距也可以由 FSD、Optimus 的更高路徑來填，圖 1b 列出模型試過的幾種，都不夠。Robotaxi、FSD、Optimus 都沒有分部財報可對，路徑是假設。",
          "Recon!C15、C16；SOTP!C16:E16；DCF!C6；Val!C9:C12。")
sec1 = sec("s1", "1　命題與核心問題", "模型的命題：Tesla 的市值主要押在三個還沒有分部揭露的業務（FSD、Robotaxi、Optimus），不是汽車與能源本業。<b>核心問題：這三個新業務要值多少，現價才說得通？</b>會計年度＝日曆年；金額為美元。") + c0 + c1 + \
    tcard("t1", "表 1", "模型問的三件事，現在各自的答案是什麼？", f"<b>股價要成立，需要的新業務價值遠大於模型給的</b>；而這幾年本業賺得少、資本支出大，現金是流出的。", props,
          "分部加總法：各業務 2035 年價值（營收 × 淨利率 × 本益比，或營收 × 市銷率）折回現值；Robotaxi 的價值另外讀 Tesla Robotaxi 分部模型。", "SOTP!D5、D8、D10、D13、D14、C16:E16；Recon!C15、C16；Val!C15:E15、C25、C33；DCF!C6。")

# ───────── 2 估值 ─────────
att_dcf = N("估值", "上檔歸因：現金流折現", "Val", "C22"); att_sotp = N("估值", "上檔歸因：分部加總", "Val", "C23")
wacc = N("估值", "折現率（WACC）", "DCF", "C9"); g = N("估值", "永續成長率", "DCF", "C10")
sotp_r = N("估值", "分部加總折現率", "In", "E114"); w_dcf = N("估值", "現金流折現權重", "In", "E156")
four = [("現金流折現（DCF）", tp_dcf), ("分部加總（代替同業比較）", tp_sotp), ("兩法各半（主要目標價）", tp), (f"市場共識（{cons_date}）", tp_cons)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"模型的兩個方法都遠低於現價 {fmt(px, 0)} 美元：現金流折現 {fmt(tp_dcf, 0)}、分部加總 {fmt(tp_sotp, 0)}，各半得 <b>{fmt(tp, 0)} 美元（{spct(up)}）</b>。賣方共識 {fmt(tp_cons, 0)} 美元，是模型的 {fmt(calc('估值', '共識 ÷ 模型目標價', tp_cons / tp, 'Recon!C4 ÷ Val!C11'), 1)} 倍。這個模型沒有做同業比較，第二個方法用分部加總代替。",
          hbar_chart(four, "美元", colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 0)}"), ml=260),
          f"目標價都是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}、永續成長率 {pct(g, 0)}，預估到 2035 年。分部加總：各業務 2035 年價值以 {pct(sotp_r, 0)} 折回 10 年。權重各 {pct(w_dcf, 0)} 是假設。上檔 {spct(up)} 之中，現金流折現那一半貢獻 {spct(att_dcf)}、分部加總那一半 {spct(att_sotp)}。共識是 44 位分析師平均，擷取後沒有更新，只作對照。",
          "Val!C9、C10、C11、C12、C13、C22、C23；Recon!C4；DCF!C9、C10；In!E114、E115、E156。")
tv_share = [wb.raw("DCF", c) for c in ("C34", "C63", "C92")]
ev = [N("表2", f"企業價值 {s}", "DCF", c) for s, c in zip(SC, ("C33", "C62", "C91"))]
pv_fcf = [N("表2", f"明確期自由現金流現值 {s}", "DCF", c) for s, c in zip(SC, ("C30", "C59", "C88"))]
val_rows = [
    ["現金流折現（美元）"] + [fmt(v, 1) for v in dcfS] + [fmt(tp_dcf, 1)],
    ["分部加總（美元）"] + [fmt(v, 1) for v in sotpS] + [fmt(tp_sotp, 1)],
    ["兩法各半（美元）"] + [fmt(v, 1) for v in tpS] + [fmt(tp, 1)],
    ["相對現價"] + [spct(calc("表2", f"情境目標價相對現價 {i}", U(v), "Val!C7:E7 ÷ Val!C12 − 1"), 0) for i, v in enumerate(tpS)] + [spct(up)],
    ["情境權重"] + [pct(v, 0) for v in wS] + ["100%"],
    ["2035 年以前自由現金流的現值（十億美元）"] + [B(v, 1) for v in pv_fcf] + ["—"],
    ["企業價值（十億美元）"] + [B(v, 1) for v in ev] + ["—"],
]
t2 = tcard("t2", "表 2", "三個情境各算出多少？", f"樂觀情境 {fmt(tpS[0], 0)} 美元、基準 {fmt(tpS[1], 0)}、保守 {fmt(tpS[2], 0)}，<b>三個情境都低於現價的一半</b>。保守情境的現金流折現是 0：企業價值為負（{B(ev[2], 1)} 十億美元），加上淨現金後股權價值仍為負，每股以 0 計。基準情境 2035 年以前的現金流現值是負的（{B(pv_fcf[1], 1)} 十億美元），價值全靠 2035 年以後。",
           table(["項目"] + SC + ["加權"], val_rows),
           "各情境不同的地方是 Robotaxi 營收與價值、Optimus 台數與市占；車輛、FSD、能源三個情境相同。", "Val!C4:E7、C9:C11；DCF!C30、C33、C59、C62、C88、C91。")
sec2 = sec("s2", "2　估值") + c2 + t2

# ───────── 3 敏感度 ─────────
NAMES = {5: "β 1.26／1.86", 6: "股權風險溢酬 4%／6%", 7: "折現率 ±1 個百分點", 8: "永續成長率 2%／4%", 9: "新投資報酬率高於折現率 5 個百分點", 10: "終值改用另一種算法", 11: "稅率 20%",
         12: "汽車毛利率 ±3 個百分點", 13: "FSD 營收 ×0.6／×1.4", 14: "Robotaxi 營收 ×0.5／×1.5", 15: "Optimus 市占 ×0.25／×2", 16: "Optimus 2027 年售價 3 萬／6 萬美元",
         17: "Optimus 2035 年售價 1.8 萬／3.5 萬美元", 18: "Optimus 每台材料成本 3.5 萬／6.5 萬美元", 19: "Optimus 成本學習率 10%／25%", 20: "Optimus 製造附加成本", 21: "Optimus 銷售服務費用",
         22: "Optimus 每台產能的資本支出", 23: "2026 年資本支出 190／220 億美元", 24: "2027 年資本支出占營收 18%／32%", 25: "2035 年資本支出占營收 6%／10%", 26: "設備折舊年限 6／10 年",
         27: "營運資金", 28: "晶片廠額外資本支出（每年 150 億美元，兩年）", 29: "執行長獎酬股數", 30: "分部加總折現率 12%／18%", 31: "分部加總折現年數 9 年", 32: "車輛業務本益比 8／16 倍",
         33: "車輛業務淨利率 8%／14%", 34: "能源與服務本益比 10／20 倍", 35: "能源與服務淨利率 10%／18%", 36: "成長業務市銷率係數 0.5／1.0", 37: "現金流折現權重 30%／70%", 38: "服務及其他占汽車營收 17%／25%"}


def sens(rows, fig):
    out = []
    for r in rows:
        lo, hi = wb.raw("Sens", f"D{r}"), wb.raw("Sens", f"E{r}")
        a = reg(P, fig, f"{NAMES[r]} 低案相對基準", lo / tp - 1, f"本頁計算：Sens!D{r} ÷ Val!C11 − 1") if isinstance(lo, float) else None
        b = reg(P, fig, f"{NAMES[r]} 高案相對基準", hi / tp - 1, f"本頁計算：Sens!E{r} ÷ Val!C11 − 1") if isinstance(hi, float) else None
        out.append((NAMES[r], a, b, r))
    out.sort(key=lambda t: -max(abs(x) for x in t[1:3] if x is not None))
    return out


sb = sens(list(range(12, 29)) + [38], "圖3"); sv = sens(list(range(5, 12)) + list(range(29, 38)), "圖4")
c3 = card("c3", "圖 3", "營運假設裡，哪幾項最能推動目標價？",
          f"<b>Optimus 市占</b>最大：加倍 {spct(sb[0][2])}、只剩四分之一 {spct(sb[0][1])}。其次是 Optimus 2035 年售價與 FSD 營收。即使取最有利的一項，目標價也只到 {fmt(opt_hi, 0)} 美元，離升一級的 {fmt(tp_upg, 0)} 美元還很遠。",
          tornado([t[:3] for t in sb[:8]]),
          f"一次只改一項、其餘不動，整本模型重算。圖上是影響最大的 8 項（共 {len(sb)} 項）。「低案／高案」指輸入值的低與高，不代表對目標價不利或有利，例如售價、成本要逐項看方向。", "Sens!D12:E28、D38:E38；Val!C11。")
c4 = card("c4", "圖 4", "估值方法的設定裡，哪幾項最能推動目標價？",
          f"三項影響最大：<b>成長業務的市銷率係數、兩個方法的權重、分部加總的折現率</b>，每一項的低高案相差至少 {pct(min(abs(sv[i][1] - sv[i][2]) for i in range(3)), 1)}；和營運假設裡的 Optimus 市占同一量級。這三項都是假設，沒有外部依據。",
          tornado([t[:3] for t in sv[:8]]),
          f"圖上是影響最大的 8 項（共 {len(sv)} 項）。現金流折現權重降到 30%（多看分部加總）時目標價 {fmt(N('圖4', '權重 30% 的目標價', 'Sens', 'D37'), 0)} 美元，升到 70% 時 {fmt(N('圖4', '權重 70% 的目標價', 'Sens', 'E37'), 0)} 美元。", "Sens!D5:E11、D29:E37；Val!C11。")
sec3 = sec("s3", "3　敏感度", "兩張圖都是加權目標價相對基準的變動。所有低高案的評等都是強力放空。") + c3 + c4

# ───────── 4 反向 DCF ─────────
need_px_B = N("反向", "支持現價所需基準情境 Robotaxi 價值", "Recon", "D15")
need_up_B = N("反向", "升一級所需基準情境 Robotaxi 價值", "Recon", "D16")
chk_need = (px - tp) * shares / (1 - w_dcf) / (1 + sotp_r) / 1000
assert abs(chk_need / need_px - 1) < 0.01, (chk_need, need_px)          # Robotaxi 價值只進分部加總那一半
rev_rows = [
    ["目標價等於現價", fmt(px, 0), fmt(need_px, 0), fmt(need_px_B, 0), fmt(calc("表3", "所需價值 ÷ 市值", need_px * 1000 / mcap, "Recon!C15 × 1000 ÷ DCF!C6"), 2) + " 倍"],
    ["升一級（強力放空 → 放空）", fmt(tp_upg, 0), fmt(need_up, 0), fmt(need_up_B, 0), fmt(calc("表3", "升一級所需價值 ÷ 市值", need_up * 1000 / mcap, "Recon!C16 × 1000 ÷ DCF!C6"), 2) + " 倍"],
]
t3 = card("t3", "表 3", "股價要成立，Robotaxi 得值多少？",
          f"要比模型多 <b>{fmt(need_px, 0)} 十億美元</b>，是現在整家公司市值（{B(mcap, 0)} 十億美元）的 {fmt(need_px * 1000 / mcap, 1)} 倍；模型樂觀情境只給 {B(rtv[0], 0)} 十億美元。數字這麼大的原因之一：Robotaxi 的價值只進分部加總那一半，要補兩倍才補得回來。",
          table(["目標", "目標價（美元）", "Robotaxi 價值要多加（十億美元）", "基準情境 Robotaxi 價值變成（十億美元）", "多加的金額是現在市值的"], rev_rows),
          "模型的反解：三個情境的 Robotaxi 分部價值同時加一個金額，求加權目標價等於目標值。是線性近似，股數固定。這裡只反解 Robotaxi 一項，表示「如果差距全由 Robotaxi 補」需要多少；實際上也可能由 Optimus 或 FSD 補，模型沒有算那兩種。", "Recon!C15:D16；DCF!C6；SOTP!C16、D20；In!E114、E156。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t3

# ───────── 5 損益 ─────────
HQ = {"FY2023": ["V", "W", "X", "Y"], "FY2024": ["Z", "AA", "AB", "AC"]}
ENG = {"rev": 2, "gp": 4, "opex": 5, "ebit": 6, "non": 7, "pbt": 8, "tax": 9, "mi": 11, "ni": 12}


def hist(fy, key):
    r = ENG[key]; cols = HQ[fy]
    v = sum(wb.raw("Non-GAAP", f"{c}{r}") for c in cols)
    return reg(P, "表4", f"{fy} {key}（四季合計）", v, f"本頁計算：Non-GAAP!{cols[0]}{r}:{cols[-1]}{r} 合計")


def hshares(fy):
    cols = HQ[fy]
    v = sum(wb.raw("Non-GAAP", f"{c}34") for c in cols) / 4
    return reg(P, "表4", f"{fy} 稀釋股數（四季平均）", v, f"本頁計算：Non-GAAP!{cols[0]}34:{cols[-1]}34 平均")


PLR = {"rev": 43, "gp": 45, "opex": 47, "ebit": 48, "non": 49, "pbt": 50, "tax": 51, "mi": 52, "ni": 53, "sh": 54, "eps": 55}
plB = {k: row("表4", f"基準 {k}", "PL", r, YC[:6], YRS[:6]) for k, r in PLR.items()}
h = {fy: {k: hist(fy, k) for k in ENG} for fy in HQ}
for fy in HQ:
    h[fy]["sh"] = hshares(fy)
    h[fy]["eps"] = calc("表4", f"{fy} 每股盈餘", h[fy]["ni"] / h[fy]["sh"], "淨利 ÷ 四季平均稀釋股數")
# 檢查歷史引擎與 PL 的 FY2025 一致
assert abs(sum(wb.raw("Non-GAAP", f"{c}2") for c in ["AD", "AE", "AF", "AG"]) - plB["rev"][0]) < 1
IS_cols = ["FY2023", "FY2024"] + YRS[:6]
gv = lambda k: [h["FY2023"][k], h["FY2024"][k]] + plB[k]
is_rows = []
for nm, k, d in [("營收", "rev", 1), ("毛利", "gp", 1), ("營業費用", "opex", 1), ("營業利益", "ebit", 1), ("業外", "non", 1), ("稅前淨利", "pbt", 1), ("所得稅", "tax", 1), ("少數股權", "mi", 2), ("淨利", "ni", 1)]:
    is_rows.append([nm] + [B(v, d) for v in gv(k)])
    if k == "gp":
        is_rows.append(["　毛利率"] + [pct(a / b, 1) for a, b in zip(gv("gp"), gv("rev"))])
    if k == "ebit":
        is_rows.append(["　營業利益率"] + [pct(a / b, 1) for a, b in zip(gv("ebit"), gv("rev"))])
is_rows.append(["稀釋股數（百萬股）"] + [fmt(v, 0) for v in gv("sh")])
is_rows.append(["每股盈餘（美元）"] + [fmt(v, 2) for v in gv("eps")])
opm = [calc("表4", f"營業利益率 {y}", a / b, "營業利益 ÷ 營收") for y, a, b in zip(IS_cols, gv("ebit"), gv("rev"))]
epsA = row("圖5", "每股盈餘 樂觀", "PL", 26, YC[:6], YRS[:6]); epsC = row("圖5", "每股盈餘 保守", "PL", 84, YC[:6], YRS[:6])
epsB = plB["eps"]
he = [h["FY2023"]["eps"], h["FY2024"]["eps"]]
tax23 = h["FY2023"]["tax"]
c5 = card("c5", "圖 5", "每股盈餘往哪裡走？",
          f"往下，2027–2028 年接近零：基準情境 2025 年 {fmt(epsB[0], 2)} 美元 → 2026 年 {fmt(epsB[1], 2)} → 2027 年 {fmt(epsB[2], 2)} → 2028 年 {fmt(epsB[3], 2)}，2030 年回到 {fmt(epsB[5], 2)} 美元。樂觀情境 2030 年 {fmt(epsA[5], 2)} 美元。<b>以現價計，是 2030 年樂觀情境盈餘的 {fmt(calc('圖5', '現價 ÷ 2030 樂觀每股盈餘', px / epsA[5], 'Val!C12 ÷ PL!H26'), 0)} 倍</b>。",
          line_chart(IS_cols, [{"name": "樂觀", "y": [None, None, None] + epsA[1:], "color": C[1], "dash": True, "label_pts": [7]},
                               {"name": "基準", "y": he + epsB, "color": C[0], "label_pts": [0, 2, 4, 7]},
                               {"name": "保守", "y": [None, None, None] + epsC[1:], "color": C[2], "dash": True, "label_pts": [7]}], "美元／股", split=3),
          f"一般公認會計原則（GAAP）稀釋每股盈餘。2023 年偏高是因為當年所得稅為負（{B(tax23, 1)} 十億美元；模型沒有註明原因）。2026 年＝前三季實績加第四季預估。獲利下滑的來源：營業費用由 2025 年 {B(plB['opex'][0], 1)} 增到 2027 年 {B(plB['opex'][2], 1)} 十億美元，毛利只由 {B(plB['gp'][0], 1)} 增到 {B(plB['gp'][2], 1)} 十億美元。",
          "PL!C55:H55、C26:H26、C84:H84、C45:E47；Non-GAAP 第 9、12、34 列 V:AC 欄。")
t4 = tcard("t6", "表 4", "標準損益表（GAAP；2023–2025 年實績，2026–2030 年基準情境預估）",
           f"營收由 2025 年 {B(plB['rev'][0], 0)} 增到 2030 年 {B(plB['rev'][5], 0)} 十億美元，但<b>營業利益率由 {pct(opm[2], 1)} 掉到 2027 年 {pct(opm[4], 1)}</b>，2030 年才回到 {pct(opm[7], 1)}。",
           table(["十億美元"] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(IS_cols)], is_rows),
           f"2023、2024 年由模型內的季度引擎四季加總（本頁計算），2025 年起取模型損益頁。2026 年含前三季實績。2024 年營收四季加總 {B(h['FY2024']['rev'], 1)} 十億美元，比模型記錄的年報數 {B(N('表4', 'FY2024 年報營收', 'Hist', 'F48'), 1)} 十億美元多約 1 億美元（模型已註記），表內用四季加總。", "PL!C43:H55；Non-GAAP 第 2–12、34 列 V:AC 欄。")
sec5 = sec("s5", "5　損益") + c5 + t4

# ───────── 6 驅動因子 ─────────
SEG = [("車輛銷售、碳權、租賃", [35, 38, 39]), ("服務及其他", [40]), ("能源", [41]), ("FSD", [36]), ("Robotaxi", [37]), ("Optimus", [42])]
segv = {}
for nm, rs in SEG:
    parts = [row("圖6", f"基準 {nm} 第{r}列", "PL", r) for r in rs]
    segv[nm] = [sum(x) / 1000 for x in zip(*parts)]
revB = row("圖6", "基準 合併營收", "PL", 43)
newB = [calc("圖7", f"新業務占營收 基準 {y}", (segv["FSD"][i] + segv["Robotaxi"][i] + segv["Optimus"][i]) * 1000 / revB[i], "（PL 第 36、37、42 列）÷ 第 43 列") for i, y in enumerate(YRS)]


def newshare(rs, rr, tag_):
    a = [row("圖7", f"{tag_} 第{r}列", "PL", r) for r in rs]; t = row("圖7", f"{tag_} 合併營收", "PL", rr)
    return [calc("圖7", f"新業務占營收 {tag_} {y}", sum(x) / t[i], "FSD＋Robotaxi＋Optimus ÷ 合併營收") for i, (y, x) in enumerate(zip(YRS, zip(*a)))]


newA = newshare([7, 8, 13], 14, "樂觀"); newC = newshare([65, 66, 71], 72, "保守")
SVC_R = next(i for i in range(4, 900) if "服務及其他 ÷ 汽車營收" in str(wb.raw("In", f"B{i}") or ""))
seg_rows = [[nm] + [fmt(segv[nm][i], 1) for i in (0, 1, 2, 3, 5, 7, 10)] for nm, _ in SEG] + [["合併營收"] + [B(revB[i], 1) for i in (0, 1, 2, 3, 5, 7, 10)]]
c6 = card("c6", "圖 6", "營收由哪些業務組成，成長從哪裡來？",
          f"到 2030 年為止主要還是賣車：基準情境 2030 年營收 {B(revB[5], 0)} 十億美元，FSD、Robotaxi、Optimus 合計只占 {pct(newB[5], 0)}。<b>三個新業務要到 2031 年以後才放大</b>，2035 年占 {pct(newB[10], 0)}。",
          bar_chart(YRS, [{"name": nm, "y": segv[nm]} for nm, _ in SEG], "十億美元", stacked=True, labels=False, split=2) +
          fold(table(["十億美元", "FY2025", "FY2026", "FY2027", "FY2028", "FY2030", "FY2032", "FY2035"], seg_rows), "展開分部營收推導表"),
          f"官方分部只有汽車（含 FSD、Robotaxi、碳權、租賃、服務及其他）與能源；服務及其他 2027 年起取前五項合計的 {pct(N("圖6", "服務及其他占汽車營收", "In", f"E{SVC_R}"), 1)}（公司 2026 年第三季實績）；Optimus 還沒有列報，是模型另加的一列。車輛、FSD、能源三個情境相同；Robotaxi 讀 Tesla Robotaxi 分部模型，Optimus＝全球人形機器人出貨 × Tesla 市占 × 售價。", "PL!C35:M43。")
c7 = card("c7", "圖 7", "三個新業務占營收多少？三個情境差多少？",
          f"2030 年：樂觀 {pct(newA[5], 0)}、基準 {pct(newB[5], 0)}、保守 {pct(newC[5], 0)}。2035 年：樂觀 {pct(newA[10], 0)}、基準 {pct(newB[10], 0)}、保守 {pct(newC[10], 0)}。<b>情境之間差在 Robotaxi 與 Optimus</b>，FSD 三個情境用同一條路徑。",
          line_chart(YRS, [{"name": "樂觀", "y": [v * 100 for v in newA], "color": C[1], "label_pts": [5, 10]}, {"name": "基準", "y": [v * 100 for v in newB], "color": C[0], "label_pts": [5, 10]},
                           {"name": "保守", "y": [v * 100 for v in newC], "color": C[2], "label_pts": [5, 10]}], "% 的合併營收", split=2),
          "新業務＝FSD＋Robotaxi＋Optimus 的營收 ÷ 合併營收。", "PL 第 7、8、13、14、36、37、42、43、65、66、71、72 列 C:M 欄。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + c7

# ───────── 7 專屬模組 ─────────
segA = [N("圖8", f"2035 年價值 {nm}（樂觀）", "SOTP", f"C{r}") for nm, r in seg_keys]
segC = [N("圖8", f"2035 年價值 {nm}（保守）", "SOTP", f"E{r}") for nm, r in seg_keys]
ps_fsd = N("圖8", "FSD 市銷率", "SOTP", "D7"); ps_opt = N("圖8", "Optimus 市銷率", "SOTP", "D12")
fsd35 = N("圖8", "FSD 2035 年營收", "SOTP", "D6"); opt35 = N("圖8", "Optimus 2035 年營收（基準）", "SOTP", "D11")
pvB = N("圖8", "折回現值（基準）", "SOTP", "D15")
sotp_rows = [[nm, B(a, 0), B(b, 0), B(c, 0)] for (nm, _), a, b, c in zip(seg_keys, segA, segB, segC)] + \
            [["合計（2035 年價值）"] + [B(N("圖8", f"2035 年價值合計 {s}", "SOTP", f"{c}14"), 0) for s, c in zip(SC, "CDE")],
             ["折回現值"] + [B(N("圖8", f"折回現值 {s}", "SOTP", f"{c}15"), 0) for s, c in zip(SC, "CDE")],
             ["Robotaxi 分部價值（現值）"] + [B(v, 1) for v in rtv],
             ["每股（12 個月後，美元）"] + [fmt(v, 1) for v in sotpS]]
c8 = card("c8", "圖 8", f"分部加總（基準情境，每股 {fmt(sotpS[1], 0)} 美元）裡，各業務值多少？",
          f"<b>最大的一塊是 FSD</b>：2035 年價值 {B(segB[1], 0)} 十億美元（2035 年營收 {B(fsd35, 1)} 十億美元 × 市銷率 {fmt(ps_fsd, 1)} 倍），其次 Optimus {B(segB[3], 0)}（營收 {B(opt35, 1)} × {fmt(ps_opt, 1)} 倍）。車輛本業 {B(segB[0], 0)}、能源與服務 {B(segB[2], 0)}。Robotaxi 在基準情境是 {B(rtv[1], 1)} 十億美元。三情境加權的 {fmt(tp_sotp, 0)} 美元另含樂觀情境較高的 Optimus 與 Robotaxi。",
          hbar_chart([(nm, v / 1000) for (nm, _), v in zip(seg_keys, segB)], "十億美元（2035 年價值，基準情境）", ml=260) +
          fold(table(["十億美元"] + SC, sotp_rows), "展開三情境的分部加總"),
          f"2035 年價值合計以 {pct(sotp_r, 0)} 折回 10 年得現值 {B(pvB, 0)} 十億美元（基準），再加 Robotaxi 分部價值、除以股數、往後推 12 個月。圖上是折現前的 2035 年價值，Robotaxi 的數字是現值，兩者口徑不同，所以 Robotaxi 不畫在圖上。市銷率＝2035 年營收年增率 × 100 × 係數 {fmt(N('圖8', '市銷率係數', 'In', 'E120'), 1)}，是假設。<b>為什麼分部加總（{fmt(tp_sotp, 0)}）遠高於現金流折現（{fmt(tp_dcf, 0)}）：</b>分部加總直接給 FSD 與 Optimus 高市銷率，沒有扣掉做到那個營收要花的研發與資本支出；現金流折現有扣，而且 2035 年之後不給超額成長。兩個數字都低於現價，所以方向不靠權重。",
          "SOTP!C5:E16、D6、D7、D11、D12；Val!C5:E5；In!E114。")
dl = [row("圖9", f"Optimus 對外交付 {s}", "Optimus", r, YC[2:], YRS[2:]) for s, r in zip(SC, (9, 23, 37))]
shB = row("圖9", "Tesla 占全球人形出貨（基準）", "Optimus", 22, YC[2:], YRS[2:])
bom35 = N("圖9", "2035 年每台材料成本（基準，千美元）", "Recon", "B22"); bom_ref = N("圖9", "券商估計材料成本中點（千美元）", "Recon", "C22")
gm27 = N("圖9", "Optimus 2027 年毛利率（基準）", "Recon", "B21")
c9 = card("c9", "圖 9", "Optimus 每年交多少台？",
          f"基準情境 2027 年 {fmt(dl[1][0], 0)} 台、2030 年 {fmt(dl[1][3] / 1e4, 0)} 萬台、2035 年 {fmt(dl[1][8] / 1e4, 0)} 萬台；樂觀 2035 年 {fmt(dl[0][8] / 1e4, 0)} 萬台、保守 {fmt(dl[2][8] / 1e4, 1)} 萬台。基準情境假設 Tesla 2030 年拿下全球人形機器人出貨的 {pct(shB[3], 0)}。<b>整條路徑都是假設，公司還沒有對外交付</b>。",
          line_chart(YRS[2:], [{"name": s, "y": [v / 1e4 for v in d], "color": col, "label_pts": [3, 8]} for s, d, col in zip(["樂觀", "基準", "保守"], dl, (C[1], C[0], C[2]))], "萬台／年"),
          f"交付量＝全球人形機器人出貨（讀人形機器人線）× Tesla 市占（本模型的假設）。售價由 2027 年 {fmt(N('圖9', '售價 2027（千美元）', 'Optimus', 'E4') / 10, 0)} 萬美元降到 2035 年 {fmt(N('圖9', '售價 2035（千美元）', 'Optimus', 'M4') / 10, 1)} 萬美元。模型算出 2035 年每台材料成本 {fmt(bom35, 1)} 千美元，低於券商估計的中點 {fmt(bom_ref, 0)} 千美元；2027 年毛利率 {pct(gm27, 0)}。",
          "Optimus!E9:M9、E22:M22、E23:M23、E37:M37；Recon!B21、B22、C22。")
fcfB = row("圖10", "自由現金流（基準）", "PL", 60)
capexB = row("圖10", "資本支出（基準）", "PL", 58)
first_pos = next(y for y, v in zip(YRS[1:], fcfB[1:]) if v > 0)
c10 = card("c10", "圖 10", "這幾年的現金夠用嗎？",
           f"基準情境 2026–2030 年每年都是流出，合計 <b>{B(gate[1], 1)} 十億美元</b>，超過手上的淨現金與投資 {B(netcash, 1)} 十億美元；{first_pos[2:]} 年才轉正。原因是資本支出：2025 年 {B(capexB[0], 1)} 十億美元，2026 年 {B(capexB[1], 0)}、2027 年 {B(capexB[2], 1)}。收支關卡不通過。",
           bar_chart(YRS, [{"name": "自由現金流", "y": [v / 1000 for v in fcfB]}], "十億美元", split=2),
           f"自由現金流＝淨利＋折舊＋股票薪酬 − 資本支出。樂觀情境 2026–2030 年合計 {B(gate[0], 1)}、保守 {B(gate[2], 1)} 十億美元。最低單年 {B(min_fcf, 1)} 十億美元。2027 年起的資本支出占營收比（{pct(N('圖10', '核心資本支出占營收 2027', 'DCF', 'D49'), 0)} 逐年降到 2035 年 {pct(N('圖10', '核心資本支出占營收 2035', 'DCF', 'L49'), 0)}）是假設，公司還沒有給 2027 年指引。本檔已是強力放空，收支關卡不改變評等。",
           "PL!C58:M58、C60:M60；Val!C15:E15、C32、C33。")
rtR = [row("表5", f"Robotaxi 營收 {s}", "PL", r) for s, r in zip(SC, (8, 37, 66))]
rt_rows = [[f"Robotaxi 營收 {y}（十億美元）"] + [B(rtR[k][i], 1) for k in range(3)] for y, i in (("FY2028", 3), ("FY2030", 5), ("FY2035", 10))] + [["Robotaxi 分部價值（現值，十億美元）"] + [B(v, 1) for v in rtv]]
t5 = tcard("t5", "表 5", "Robotaxi 三個情境差多少？",
           f"差距極大：2035 年營收樂觀 {B(rtR[0][10], 0)}、基準 {B(rtR[1][10], 0)}、保守 {B(rtR[2][10], 1)} 十億美元；分部價值 {B(rtv[0], 0)}、{B(rtv[1], 1)}、{B(rtv[2], 1)} 十億美元。<b>基準情境有 {B(rtR[1][10], 0)} 十億美元營收但價值接近零</b>。推論：分部模型算出來的成本幾乎吃掉收入。",
           table(["項目"] + SC, rt_rows),
           "營收與價值都讀 Tesla Robotaxi 分部模型 v0.4（自有車隊全額加車主車輛抽成）。", "PL!C8:M8、C37:M37、C66:M66；SOTP!C16:E16。")
sec7 = sec("s7", "7　Tesla 專屬：分部加總、Optimus、現金收支、Robotaxi") + c8 + c9 + c10 + t5

# ───────── 8 對帳 ─────────
YC9 = list("CDEFGHIJK"); Y9 = YRS[2:]
fsd_m = row("圖11", "本模型 FSD 營收", "對帳", 36, YC9, Y9)
fsd_l = [row("圖11", f"線自估 FSD 營收 {s}", "對帳", r, YC9, Y9) for s, r in (("低", 39), ("基準", 40), ("高", 41))]
fsd_gap = row("圖11", "本模型 ÷ 線自估基準 − 1", "對帳", 42, YC9, Y9)
c11 = card("c11", "圖 11", "FSD 的營收路徑，和智慧車線自己估的差多少？",
           f"2027–2028 年模型比較低，之後越拉越開：2030 年模型 {B(fsd_m[3], 1)} 十億美元、線自估基準 {B(fsd_l[1][3], 1)}（高 {spct(fsd_gap[3], 0)}）；2035 年 {B(fsd_m[8], 1)} 對 {B(fsd_l[1][8], 1)}（高 {spct(fsd_gap[8], 0)}），還略高於線自估的高情境 {B(fsd_l[2][8], 1)}。<b>FSD 是分部加總裡最大的一塊，而它用的是偏高的那條路徑</b>。",
           line_chart(Y9, [{"name": "本模型", "y": [v / 1000 for v in fsd_m], "color": C[0], "label_pts": [3, 8]},
                           {"name": "線自估：高", "y": [v / 1000 for v in fsd_l[2]], "color": C[1], "dash": True, "label_pts": [8]},
                           {"name": "線自估：基準", "y": [v / 1000 for v in fsd_l[1]], "color": C[2], "label_pts": [3, 8]},
                           {"name": "線自估：低", "y": [v / 1000 for v in fsd_l[0]], "color": "#9aa0a6", "dash": True, "label_pts": [8]}], "十億美元"),
           "模型的 FSD 路徑沿用原始分析檔的假設（滲透率每年加 5 個百分點到 60%）。模型的說明：兩條路徑的輸入都以假設為主，線自估沒有更強的證據，所以基準沿用原路徑。推論（未重跑）：若改用線自估基準，分部加總與目標價會更低，評等不變。", "對帳!C36:K36、C39:K42。")
orig_tp = N("表6", "原始分析檔未來一年目標價", "Recon", "C6"); orig_rt = N("表6", "原始分析檔 Robotaxi 價值（十億美元）", "Recon", "C8"); rt_now = N("表6", "本模型 Robotaxi 價值（十億美元）", "Recon", "B8")
share_ok = [S("表6", f"Optimus 市占對線 {s}", "對帳", f"L{r}") for s, r in zip(SC, (28, 30, 32))]
assert all(x == "OK" for x in share_ok)
rt_ps = calc('表6', 'Robotaxi 價值下修折合每股（12 個月後）', (orig_rt - rt_now) * 1000 / shares * (1 + sotp_r), '（Recon!C8 − B8）× 1000 ÷ SOTP!D20 ×（1＋In!E114）')
d7 = N('表6', '原始檔目標價 對 本版基準分部加總 的差', 'Recon', 'D7'); opt_ps = N('表6', 'Optimus 分部價值每股（基準）', 'Recon', 'B19')
rt_tp = calc('表6', 'Robotaxi 價值若回到原始檔水準的加權目標價（線性近似）', tp + rt_ps * (1 - w_dcf), 'Val!C11 ＋ 每股差 ×（1 − In!E156）')
assert rating(rt_tp / px - 1) in ('放空', '強力放空')
rec_rows = [
    ["加權目標價 對 市場共識", f"{fmt(tp, 1)} 美元", f"{fmt(tp_cons, 1)} 美元", f"共識是模型的 {fmt(tp_cons / tp, 1)} 倍。推論：市場對 Robotaxi、Optimus 給的價值遠高於模型；模型沒有共識的分部拆解可以驗證"],
    ["加權目標價 對 原始分析檔", f"{fmt(tp, 1)} 美元", f"{fmt(orig_tp, 1)} 美元", "差異來自加入現金流折現、Robotaxi 改讀分部模型、加入 Optimus"],
    ["Robotaxi 價值（基準）對 原始分析檔", f"{fmt(rt_now, 1)} 十億美元", f"{fmt(orig_rt, 0)} 十億美元", f"原始分析檔用 2035 年營收 × 市銷率；分部模型逐年算成本後接近零。在分部加總、基準情境的口徑下，這一項等於每股少 {fmt(rt_ps, 0)} 美元（本頁計算）。原始檔 {fmt(orig_tp, 0)} 美元降到本版基準情境分部加總 {fmt(sotpS[1], 0)} 美元，差 {fmt(-d7, 0)} 美元，其中新加的 Optimus 補回 {fmt(opt_ps, 0)} 美元。加權目標價再低到 {fmt(tp, 0)} 美元，是因為另一半用現金流折現（{fmt(tp_dcf, 0)} 美元）"],
    ["Optimus 市占 對 人形機器人線", "三情境一致", "一致", "模型的市占就是線的龍頭占比，沒有獨立估計"],
    ["FSD 營收 對 智慧車線自估", f"2035 年 {B(fsd_m[8], 1)} 十億美元", f"{B(fsd_l[1][8], 1)} 十億美元", "見圖 11"],
    ["Robotaxi 毛利率（現金流折現用）", "55%（假設）", "分部模型的每英里成本", "兩邊口徑不同，模型列為待對帳"],
    ["資料中心新增 GW（Wattonomics）", "沒有使用", "—", "Tesla 的訓練算力資本支出沒有單獨建模，資料中心放慢的新證據不會直接改變這檔的數字"],
]
t6 = tcard("t7", "表 6", "模型和外面、和各線對得起來嗎？",
           f"<b>和市場差最多</b>：共識目標價 {fmt(tp_cons, 0)} 美元對模型 {fmt(tp, 0)} 美元。和原始分析檔的 {fmt(orig_tp, 0)} 美元比，最大差異是 Robotaxi 的價值由 {fmt(orig_rt, 0)} 十億美元降到接近零。這檔不受資料中心 GW 下修影響。",
           table(["對照項目", "本模型", "對照值", "說明"], rec_rows, num_from=9),
           "對照值取自模型的對帳頁與反解頁。Optimus 市占的「一致」不是獨立驗證：線上的占比就是配合本模型設定的。", "Recon!B4:C8；對帳!C36:K42、L28:L32。")
sec8 = sec("s8", "8　對帳") + c11 + t6

# ───────── 9 資料狀態 ─────────
chk = [("分部合計 − 合併營收（2030 年基準）", "PL", "H44"), ("現金流折現各列加總（樂觀）", "DCF", "C42"), ("現金流折現各列加總（基準）", "DCF", "C71"), ("現金流折現各列加總（保守）", "DCF", "C100"), ("FSD 營收：讀線 − 引擎（2030 年）", "對帳", "F38")]
chk_rows = []
for nm, sh, ce in chk:
    v = N("表7", nm, sh, ce)
    chk_rows.append([nm, f"{v:.2g}", '<span class="good">通過</span>' if abs(v) < 1e-6 else '<span class="bad">不為 0</span>'])
assert all("通過" in r[2] for r in chk_rows)
rng_ok = S("表7", "基準落在情境與方法區間內", "Val", "C28")
dates = [["股價", S("表7", "股價日", "README", "B16")[:13]], ["財報", S("表7", "財報", "README", "B17")], ["無風險利率", S("表7", "無風險利率日", "README", "B18")],
         ["市場共識目標價", S("表7", "共識日", "README", "B20")], ["上游", "Tesla Robotaxi 分部模型 v0.4、人形機器人線 v0.4、智慧車線 v0.2"]]
t7 = tcard("t8", "表 7", "模型自己的核對列都通過嗎？這份資料多新？",
           f"模型版本 {ver}，狀態 <b>{'CURRENT' if 'CURRENT' in status else status}</b>；核對列全數為 0，區間檢查{rng_ok}。" + (f"股價是 {px_date} 收盤，模型已接上每週換價（2026-12-18 起）；無風險利率、共識目標價仍是逾期資料。" if SAMEPX else f"<b>股價是 {px_date} 的，沒有接上每週換價</b>；無風險利率、共識目標價也是逾期資料。"),
           table(["核對列（應為 0）", "值", "結果"], chk_rows) + table(["資料項", "資料日期"], dates, num_from=9),
           "核對列取自模型各頁。" + ("股價每週換價，會直接影響「相對現價」的每一個百分比；要到股價跌破約 " if SAMEPX else "股價逾期會直接影響「相對現價」的每一個百分比，但要到股價跌破約 ") + fmt(calc("表7", "評等升一級的股價（目標價 ÷ 0.5）", tp / 0.5, "Val!C11 ÷ 0.5"), 0) + " 美元，評等才會升到放空。", "PL!H44；DCF!C42、C71、C100；對帳!F38；Val!C28；README!B13、B16:B20。")
inval = box("什麼情況會推翻「強力放空」（可觀察）", [
    f"<b>評等升一級的門檻</b>：目標價達到 {fmt(tp_upg, 0)} 美元，或股價跌破約 {fmt(tp / 0.5, 0)} 美元。模型內沒有一個單項案例做得到前者。",
    "<b>模型自己列的失效條件</b>：2027 年 Tesla 揭露每車每日付費英里超過 100、且無安全員的城市達 10 個以上（代表 Robotaxi 成本應下修）；Optimus 2027 年底沒有開始對外交付；非 FSD 的汽車毛利率連兩季低於 15%；2027 年資本支出指引高於 350 億美元。",
    "<b>下一個檢驗點</b>：2026 年第四季法說（推論：依往年時程約在 2027 年 1 月下旬）的 2027 年資本支出指引、Robotaxi 車隊與付費趟數、FSD 訂閱數；歐盟對 FSD 的表決結果（2026 年 12 月）。",
    f"<b>最該檢查模型的地方</b>：共識目標價是模型的 {fmt(tp_cons / tp, 1)} 倍。Robotaxi 基準情境價值接近零，是與原始分析檔最大的單項差異。推論（線性近似，三個情境各加原始檔的 {fmt(orig_rt, 0)} 十億美元）：加權目標價約 {fmt(rt_tp, 0)} 美元（{spct(U(rt_tp), 0)}），{('評等會由' + rate + '升一級到' + rating(U(rt_tp))) if rating(U(rt_tp)) != rate else ('評等仍是' + rate)}，仍比現價低很多；上檔 {spct(up)} 之中，現金流折現那一半就占 {spct(att_dcf)}。",
])
pend = box("待判斷或可能要改模型輸入的地方（先列出；本頁沒有改模型）", [
    f"<b>兩個方法的權重。</b>現金流折現 {fmt(tp_dcf, 0)} 美元、分部加總 {fmt(tp_sotp, 0)} 美元，各半是假設。兩法對 2035 年後成長的假設相反。預設：維持各半；評等在 30%～70% 之間都不變。",
    "<b>Robotaxi 基準情境的價值接近零，要不要重新檢查分部模型。</b>這是與原始分析檔最大的單項差異，原始分析檔 6,267 億美元在此下修到接近零。預設：下次更新時優先檢查 Tesla Robotaxi 分部模型的每英里成本，並把現金流折現用的 55% 毛利率與分部模型對齊。".replace("6,267 億", f"{fmt(orig_rt * 10, 0)} 億"),
    "<b>FSD 路徑偏高。</b>模型用的路徑到 2035 年是智慧車線自估基準的 2.5 倍。預設：維持（兩邊都是假設），但在頁上並列。".replace("2.5 倍", f"{fmt(1 + fsd_gap[8], 1)} 倍"),
    "<b>資料逾期。</b>無風險利率、共識目標價停在 10–11 月（股價 12-18 起每週換價）。預設：下次全面更新時一併更新。" if SAMEPX else "<b>資料逾期。</b>股價、無風險利率、共識目標價都停在 11 月。預設：下次全面更新時一併更新，並把 Tesla 加進每週換價。",
    "<b>沒有做同業比較。</b>模型以分部加總代替，頁上的「四個目標價」第二個因此不是同業比較法。預設：維持（推論：Tesla 沒有合適的單一同業組；模型只寫同業組未建）。",
], cls="pend")
risk_rows = [[S("風險", f"風險 {r}", "風險登錄", f"A{r}"), S("風險", f"是否建模 {r}", "風險登錄", f"B{r}"), S("風險", f"觀察指標 {r}", "風險登錄", f"D{r}")] for r in range(4, 14)]
for r_ in risk_rows:
    r_[1] = re.sub(r"（[^）]*[a-z_]{3,}[^）]*）", "", r_[1]).replace("2,865）", "2,865 百萬美元）")
risk = box("模型的已知限制", [
    "Optimus 全部是假設（公司沒有揭露），市占路徑不是獨立估計。",
    "Robotaxi 在現金流折現裡用的毛利率（55%）和分部模型的每英里成本還沒對齊。",
    "分部加總沿用原始分析檔的口徑，沒有加回淨現金。",
    "訓練算力（AI 晶片、自建晶片廠）的資本支出沒有單獨建模，只用占營收比率與一項敏感度涵蓋。",
    "模型沒有 2023、2024 年的年度損益表，本頁由季度引擎加總。",
]) + fold(table(["未建模或只在敏感度呈現的風險", "是否建模", "觀察指標"], risk_rows, num_from=9), "展開風險登錄（10 項）")
sec9 = sec("s9", "9　資料狀態") + t7 + inval + pend + risk

# ───────── 橫幅、重點觀察 ─────────
banner = (f"<p>加權目標價 <b>{fmt(tp, 0)} 美元</b>，比 {px_date} 收盤 {fmt(px, 0)} 美元低 {pct(-up, 1)}，強力放空。現金流折現 {fmt(tp_dcf, 0)} 美元、分部加總 {fmt(tp_sotp, 0)} 美元，各占一半。把 Robotaxi、Optimus、FSD 的量調高，加權後的目標價都到不了升一級所需的 {fmt(tp_upg, 0)} 美元。"
          f"2026–2030 年自由現金流合計 {B(gate[1], 0)} 十億美元，收支不過。</p>")
assert textlen(banner) <= 200, textlen(banner)
obs = [
    f"<b>評等：{rate}。</b>加權目標價 {fmt(tp, 0)} 美元，比現價低 {pct(-up, 1)}；現金流折現 {fmt(tp_dcf, 0)}、分部加總 {fmt(tp_sotp, 0)} 美元。升一級要 {fmt(tp_upg, 0)} 美元，敏感度表的單項案例都到不了。",
    f"<b>為什麼看空：股價要成立，若差距全由 Robotaxi 來填，它的價值得比模型多 {fmt(need_px, 0)} 十億美元</b>，是現在整家公司市值的 {fmt(need_px * 1000 / mcap, 1)} 倍。模型基準情境給 {B(rtv[1], 1)}、樂觀給 {B(rtv[0], 0)} 十億美元。",
    f"<b>分部加總（基準情境的 2035 年價值，不含 Robotaxi）約七成押在 FSD 與 Optimus</b>（{pct(sh_fsd, 0)} 與 {pct(sh_opt, 0)}），兩條路徑都是假設；FSD 路徑到 2035 年是智慧車線自估基準的 {fmt(1 + fsd_gap[8], 1)} 倍。",
    f"<b>本業這幾年賺得少、現金流出。</b>每股盈餘 2025 年 {fmt(epsB[0], 2)} → 2027 年 {fmt(epsB[2], 2)} 美元；2026–2030 年自由現金流合計 {B(gate[1], 1)} 十億美元，超過淨現金與投資 {B(netcash, 1)}。",
    f"<b>最需要觀察：</b>Robotaxi 無人營運的城市數、車隊規模與每英里成本（模型的價值卡在成本）；FSD 訂閱數；Optimus 對外出貨。共識目標價 {fmt(tp_cons, 0)} 美元是模型的 {fmt(tp_cons / tp, 1)} 倍。" + ("" if SAMEPX else f"股價資料停在 {px_date}。"),
]
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
tiles = [
    ("現價", fmt(px, 0), "美元", f"{px_date} 收盤" + ("（每週換價）" if SAMEPX else "（逾期）")),
    ("加權目標價", fmt(tp, 0), "美元", f"上檔 {spct(up)}"),
    ("現金流折現", fmt(tp_dcf, 0), "美元", spct(calc("橫幅", "現金流折現相對現價", U(tp_dcf), "Val!C9 ÷ Val!C12 − 1"), 0)),
    ("分部加總", fmt(tp_sotp, 0), "美元", spct(calc("橫幅", "分部加總相對現價", U(tp_sotp), "Val!C10 ÷ Val!C12 − 1"), 0)),
    ("升一級所需目標價", fmt(tp_upg, 0), "美元", "強力放空 → 放空"),
    ("2026–2030 現金收支", B(gate[1], 0), "十億美元", "收支關卡不通過"),
]
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 v2.3（從底層資料重做；這檔的量不是資料中心 GW，不受 Wattonomics 下修影響；12-18 起現價接上每週換價）｜模型 {ver}｜現價日 {px_date}｜讀 Tesla Robotaxi 分部 v0.4、人形機器人線 v0.4、智慧車線 v0.2｜單位：美元"
foot = (f"資料：{wb.rel}（個股模型計算程式的輸出）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除，標「推論」者未經模型重跑。"
        "本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
out = page("Tesla（TSLA）個股閱讀頁", sub, rate, banner, tiles, obs, navs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
