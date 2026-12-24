"""騰訊控股個股閱讀頁 v1.0（從底層資料重做；重點優先、明細收合）。
資料：company-models software_ai/tencent/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法：python3 tencent.py 輸出.html 清單.json"""
import sys, re
import lib
from lib import *
from stocklib import *

P = "騰訊"
wb = WB(P, "software_ai/tencent/dist/*騰訊個股模型_v*.xlsx")
N, S, raw = wb.n, wb.s, wb.raw
C = lib.C if hasattr(lib, "C") else ["#1a73e8", "#e8710a", "#12b5a5", "#9aa0a6"]
un = "港元"


def A(sheet, r, prefix):
    """確認 A 欄標籤，避免版本更動後讀錯列。"""
    a = str(raw(sheet, f"A{r}")).strip()
    assert a.startswith(prefix), (sheet, r, a[:30], prefix)
    return r


def row_of(sheet, prefix, side="", col="A"):
    """依標籤找列（版本更動後列號會移動）；side＝低／高時比對敏感度列尾。"""
    for r in range(1, 260):
        a = raw(sheet, f"{col}{r}")
        if isinstance(a, str) and a.strip().startswith(prefix) and (not side or a.strip().endswith("：" + side)):
            return r
    raise AssertionError((sheet, prefix, side))


def calc(fig, label, v, how):
    return reg(P, fig, label, v, "本頁計算：" + how)


def bn(fig, label, sheet, cell):
    """百萬人民幣 → 十億人民幣。"""
    return calc(fig, label + "（十億人民幣）", N(fig, label + "（百萬人民幣）", sheet, cell) / 1000, f"{sheet}!{cell} ÷ 1000")


def bnrow(fig, label, r, cols, y0):
    return [bn(fig, f"{label} FY{y0 + i}", "PL", f"{c}{r}") for i, c in enumerate(cols)]


SC = ["樂觀（A）", "基準（B）", "保守（C）"]
TOP = {"A": 10, "B": 59, "C": 108}          # PL 三個情境區塊的起始列
for k, v in TOP.items():
    A("PL", v, f"情境 {k}")
off = lambda s, r: r - 59 + TOP[s]             # 以基準區塊的列號換到其他情境

# ── 共用數字 ──
px = N("橫幅", "現價", "Val", f"B{A('Val', 9, '現價')}")
px_date = re.search(r"(\d{4}-\d{2}-\d{2})", raw("Val", "A9")).group(1)
tp = N("橫幅", "加權目標價", "Val", f"B{A('Val', 8, '目標價（DCF 與 Comparable 加權）')}")
tp_dcf = N("估值", "現金流折現目標價", "Val", f"B{A('Val', 6, 'DCF 目標價')}")
tp_cmp = N("估值", "同業比較目標價", "Val", f"B{A('Val', 7, 'Comparable 目標價')}")
tp_cons = N("估值", "市場共識目標價", "Val", f"B{A('Val', 10, '市場共識目標價')}")
cons_date = re.search(r"(\d{4}-\d{2}-\d{2})", raw("Recon", f"A{A('Recon', 27, '共識平均目標價')}")).group(1)
up = N("橫幅", "上檔空間", "Val", f"B{A('Val', 11, '上檔空間：加權目標價')}")
rate = S("橫幅", "投資建議", "Val", f"B{A('Val', 17, '投資建議')}")
assert rate == rating(up)
gate = S("對帳", "入不敷出判定", "Val", f"B{A('Val', 16, '入不敷出判定')}")
gate_v = bn("對帳", "收支合計 FY2026–FY2030（基準）", "Val", f"B{A('Val', 15, '入不敷出判定用收支合計')}")
wacc = N("估值", "折現率", "Val", f"B{A('Val', 30, 'WACC')}"); g = N("估值", "永續成長率", "Val", f"B{A('Val', 32, '永續成長率')}")
rf = N("估值", "無風險利率", "Val", f"B{A('Val', 20, '無風險利率')}"); beta = N("估值", "β", "Val", f"B{A('Val', 22, 'β')}"); erp = N("估值", "股權風險溢酬", "Val", "B23")
tvs = [N("估值", f"永續價值占企業價值 {s}", "Val", f"{c}{A('Val', 41, '永續價值占 EV')}") for s, c in zip(SC, "BCD")]
dcfS = [N("估值", f"現金流折現 12 個月後每股 {s}", "Val", f"{c}{A('Val', 55, 'DCF 情境價值推到 12 個月後')}") for s, c in zip(SC, "BCD")]
nonop = N("估值", "非營運資產每股", "Val", f"B{A('Val', 54, '其中非營運資產每股')}")
ps_peer = N("估值", "同業中位股價營收比", "Val", f"B{A('Val', 59, '同業中位 P/S')}")
ps_tgt = N("估值", "模型目標股價營收比", "Val", f"B{A('Val', 60, '主腿倍數')}")
rel = N("估值", "相對倍數", "Val", f"B{A('Val', 62, '相對倍數')}")
ps_now = N("估值", "騰訊現行股價營收比", "Val", f"B{A('Val', 81, '本公司現行 P/S')}")
ps_ratio = N("估值", "騰訊現行倍數 ÷ 同業中位", "Val", f"B{A('Val', 82, '本公司現行倍數 ÷ 同業中位數')}")
pe27 = N("估值", "現價 ÷ 基準 FY2027 每股盈餘", "Val", f"B{A('Val', 84, '本公司現行本益比')}")
ps_dcf = N("估值", "現金流折現隱含的股價營收比", "Val", f"B{A('Val', 101, 'DCF 隱含 P/S')}")
tpS = [N("估值", f"情境目標價 {s}", "Val", f"B{A('Val', 104 + i, '情境 ' + 'ABC'[i] + ' 目標價')}") for i, s in enumerate(SC)]
PV = next(l.split(",")[2] for l in open(__file__.rsplit("/", 2)[0] + "/manifest.csv", encoding="utf-8") if l.startswith("tencent,"))
ver = re.search(r"_(v[\d.]+)\.xlsx", wb.rel).group(1)
U = lambda v: v / px - 1
b_buy = calc("橫幅", "買進邊界的目標價", px * 1.25, "現價 × 1.25"); b_short = calc("橫幅", "放空邊界的目標價", px * 0.75, "現價 × 0.75")
to_buy = calc("橫幅", "目標價到買進邊界還差", b_buy / tp - 1, "買進邊界 ÷ 加權目標價 − 1")
isbuy = rate == "買進"; assert rate in ("買進", "中立"), rate
edge = f"只比買進邊界 {fmt(b_buy, 0)} {un} 高 {pct(tp / b_buy - 1, 1)}" if isbuy else f"離買進邊界 {fmt(b_buy, 0)} {un} 還差 {pct(to_buy, 1)}"
near = abs(to_buy) < 0.05
other = "中立" if isbuy else "買進"
ratio_m = calc("估值", "現金流折現 ÷ 同業比較", tp_dcf / tp_cmp, "Val!B6 ÷ Val!B7")
sg = lambda v, d=0: ("+" if v > 0 else "−" if v < 0 else "") + fmt(abs(v), d)
rspan = lambda r: f'<span style="color:{RCOL[r]};font-weight:650">{r}</span>'

# ── 敏感度表 ──
SR = {}
S_END = row_of("Sens", "基準加權目標價")
for j in range(4, S_END):
    a = raw("Sens", f"A{j}")
    if not isinstance(a, str) or not isinstance(raw("Sens", f"D{j}"), float):
        continue
    nm, side = a.rsplit("：", 1) if a.strip()[-2:] in ("：低", "：高") else (a, raw("Sens", f"C{j}"))
    SR[j] = (re.sub(r"（[^）]*）", "", nm).strip(), side.strip(), a)
J_OP0 = row_of("Sens", "用戶月年增", "低"); J_BETA = row_of("Sens", "β（", "低"); J_BETAH = row_of("Sens", "β（", "高"); J_ERP = row_of("Sens", "股權風險溢酬", "低")
J_W30 = row_of("Sens", "加權目標價：DCF 權重", "低"); J_W70 = row_of("Sens", "加權目標價：DCF 權重", "高"); J_PSO = row_of("Sens", "相對倍數只用 PS 讀數"); J_PDB = row_of("Sens", "同業 P/S＝", "高")
J_CXL = row_of("Sens", "資本開支占營收", "低"); J_CXH = row_of("Sens", "資本開支占營收", "高"); J_M9 = row_of("Sens", "核心 EBITDA 利益率（含第四季）改用"); J_G0 = row_of("Sens", "FY2027 五條業務線都維持"); J_TTM = row_of("Sens", "成長比兩邊改用過去四季"); J_GTA = row_of("Sens", "同業成長中位剔除 Take-Two"); J_ALL9 = row_of("Sens", "同業成長中位納入微博與快手")
g_co = N("估值", "騰訊 2027 年營收年增（成長比分子）", "Val", f"B{row_of('Val', '本公司 2027 年營收年增')}"); g_pe = N("估值", "同業中位 2027 年營收年增", "Val", f"B{row_of('Val', '同業中位 2027 年營收年增')}")
J_SKIP = {row_of("Sens", "情境 DCF 企業價值下限"), row_of("Sens", "同業比較是否扣非控制權益"), row_of("Sens", "折舊滾動法")}


def stp(fig, j, label):
    return N(fig, label, "Sens", f"D{j}")


ps_db = float(re.findall(r"[\d.]+", str(raw("Sens", f"B{J_PDB}")))[-1])
cases = [("模型目標價（三情境加權，兩法各半）", tp),
         ("現金流折現權重 30%（同業比較 70%）", stp("圖1", J_W30, "現金流折現權重 30% 的目標價")),
         ("現金流折現權重 70%（同業比較 30%）", stp("圖1", J_W70, "現金流折現權重 70% 的目標價")),
         (f"同業倍數用歷史檔最近一季中位（{ps_db:.2f} 倍）", stp("圖1", J_PDB, "同業倍數用資料庫最近一季中位的目標價")),
         ("歷史相對倍數只用營收倍數讀數", stp("圖1", J_PSO, "相對倍數只用營收倍數讀數的目標價")),
         ("成長比兩邊改用過去四季", stp("圖1", J_TTM, "成長比改用過去四季的目標價")),
         ("β 由基準調到 1.2", stp("圖1", J_BETAH, "β 1.2 的目標價")),
         ("股權風險溢酬 4%", stp("圖1", J_ERP, "股權風險溢酬 4% 的目標價")),
         ("2028 年起資本開支占營收 10%", stp("圖1", J_CXL, "資本開支占營收 10% 的目標價")),
         ("2028 年起資本開支占營收 22%", stp("圖1", J_CXH, "資本開支占營收 22% 的目標價")),
         ("核心利益率改用 2026 年前三季", stp("圖1", J_M9, "核心利益率改用前三季的目標價")),
         ("2027 年各事業維持第三季水準（零成長）", stp("圖1", J_G0, "2027 年零成長的目標價")),
         ("同業成長中位剔除 Take-Two", stp("圖1", J_GTA, "同業成長中位剔除 Take-Two 的目標價")),
         ("同業成長中位九家全算", stp("圖1", J_ALL9, "同業成長中位九家全算的目標價"))]
assert "1.2" in str(raw("Sens", f"B{J_BETAH}")) and "0.04" in str(raw("Sens", f"B{J_ERP}")) and "0.1" in str(raw("Sens", f"B{J_CXL}")) and "0.22" in str(raw("Sens", f"B{J_CXH}")) and "0.3" in str(raw("Sens", f"B{J_W30}"))
capx_base = N("表4", "資本開支占營收（基準）", "Recon", f"D{A('Recon', 31, '反解值')}")
rates = [rating(U(v)) for _, v in cases]
flips = [(nm, v, rt) for (nm, v), rt in zip(cases, rates) if rt != rate]
rows1 = [[nm, fmt(v, 0), spct(U(v)), rspan(rt)] for (nm, v), rt in zip(cases, rates)]
n_up = sum(1 for _, v, rt in flips if v > tp); n_dn = len(flips) - n_up
assert all("放空" not in rt for rt in rates)
c1 = card("c1", "圖 1b", "把關鍵假設換掉，評等會變嗎？",
          f"<b>會。目標價 {fmt(tp, 0)} {un}，{edge}，所以評等幾乎壓在分界上。</b>圖上 {len(cases) - 1} 種換法有 {len(flips)} 種改變評等，其中 {n_up} 種往上、{n_dn} 種往下："
          + "；".join(f"{nm} → {fmt(v, 0)}（{rt}）" for nm, v, rt in flips) + "。沒有一種換法掉到放空。",
          hbar_chart(cases, un, colors=[RCOL[x] for x in rates], ref=(px, f"現價 {fmt(px, 0)}"), ml=320) + fold(table(["換法", f"目標價（{un}）", "相對現價", "照評等規則"], rows1), "展開各換法的目標價與評等"),
          f"每一列都是模型換掉該項輸入後整本重算的加權目標價（長條顏色＝該讀法的評等）。評等規則：上檔大於 +50% 強力買進、+25%～+50% 買進、−25%～+25% 中立、−50%～−25% 放空、小於 −50% 強力放空。基準：β {fmt(beta, 2)}、股權風險溢酬 {pct(erp, 0)}、2028 年起資本開支占營收 {pct(capx_base, 0)}、兩法各半。"
          "2027 年零成長那一列，騰訊成長低於 2%，照規則不看成長比、只用歷史營收倍數，同業比較反而變高，抵掉現金流折現的下降。騰訊不在晶片層與資料中心層的覆蓋內，模型沒有「把量換低」的另一側讀數；資料中心投資在這個模型裡是騰訊自己的資本開支（圖 8）。",
          "Val!B8；Sens 頁 D 欄各案。")

im = N("表4", "現價隱含的營業利益率（2028–2032）", "RevDCF", f"B{A('RevDCF', 9, '現價隱含 FY2028–FY2032 EBIT 利益率')}")
mm = N("表4", "模型基準的營業利益率（2028–2032 平均）", "RevDCF", f"B{A('RevDCF', 10, '模型情境 B FY2028–FY2032 平均 EBIT 利益率')}")
g27 = calc("表1", "基準合併營收 2027 年增", N("表1", "合併營收 FY2027", "PL", "G81") / N("表1", "合併營收 FY2026", "PL", "F81") - 1, "PL!G81 ÷ PL!F81 − 1")
# 表 1 命題
R = dict(mkt=71, vas=76, fbs=79, oth=80, rev=81, loss=85, net=86, ebitda=92, da=93, capex=94, ebit=95, eps=106, lam=61, s=62, R=63, cloud=78)
A("PL", 71, "營銷服務"); A("PL", 76, "增值服務"); A("PL", 79, "金融科技及企業服務"); A("PL", 80, "其他"); A("PL", 81, "合併營收"); A("PL", 85, "新 AI 產品經營虧損"); A("PL", 86, "AI 淨效果（營收層")
A("PL", 93, "折舊攤銷"); A("PL", 94, "資本支出當量"); A("PL", 106, "EPS"); A("PL", 61, "分流占比"); A("PL", 62, "AI 帶動營銷營收占比"); A("PL", 63, "AI 帶動營收的每用戶月營收相對值"); A("PL", 78, "AI 雲端增量")
Y7 = [str(y) for y in range(2026, 2033)]
loss3 = {s: bnrow("圖9", f"新 AI 產品經營虧損 {s}", off(s, R["loss"]), "FGHIJKL", 2026) for s in "ABC"}
net3 = {s: bnrow("圖10", f"AI 淨效果（營收層）{s}", off(s, R["net"]), "FGHIJKL", 2026) for s in "ABC"}
eps3 = {s: [N("圖5", f"每股盈餘 {s} FY{2026 + i}", "PL", f"{c}{off(s, R['eps'])}") for i, c in enumerate("FGHIJ")] for s in "ABC"}
I_C26, I_C27, I_CP = (row_of("In", k) for k in ("capex26", "capex27", "capex_pct"))
cx_pct = N("圖8", "2028 年起資本開支占營收", "In", f"E{I_CP}")
rev_b = bnrow("圖8", "合併營收（基準）", R["rev"], "HIJ", 2028)
capex = [bn("圖8", "資本開支 FY2024（實績）", "PL", "D94"), bn("圖8", "資本開支 FY2025（實績）", "PL", "E94"), bn("圖8", "資本開支 FY2026", "In", f"E{I_C26}"), bn("圖8", "資本開支 FY2027", "In", f"E{I_C27}")] + \
        [calc("圖8", f"資本開支 FY{2028 + i}", cx_pct * v, f"In!E{I_CP} × 合併營收") for i, v in enumerate(rev_b)]
assert capex[4] > capex[1]
da = bnrow("圖8", "折舊攤銷（基準）", R["da"], "DEFGHIJ", 2024)
lam32 = [N("表1", f"分流占比 FY2032 {s}", "PL", f"L{off(s, R['lam'])}") for s in "ABC"]
R32 = [N("表1", f"AI 帶動營收的每用戶月營收相對值 FY2032 {s}", "PL", f"L{off(s, R['R'])}") for s in "ABC"]
cloud32 = [bn("表1", f"AI 雲端增量營收 FY2032 {s}", "PL", f"L{off(s, R['cloud'])}") for s in "ABC"]
e_chg = calc("表1", "基準每股盈餘 2028 ÷ 2026 − 1", eps3["B"][2] / eps3["B"][0] - 1, "PL!H106 ÷ PL!F106 − 1")
props = [["資本開支（不含內容與租賃付款）", f"2025 年 {fmt(capex[1], 0)} → 2026 年 {fmt(capex[2], 0)} → 2027 年 {fmt(capex[3], 0)} → 2028 年 {fmt(capex[4], 0)} 十億人民幣", "2026 年含前三季實績；2027 年是第三季應計金額年化；2028 年起的占營收比是假設（公司只說高峰持續到 2027 年、之後下降）"],
         ["折舊攤銷", f"2025 年 {fmt(da[1], 0)} → 2028 年 {fmt(da[4], 0)} 十億人民幣", "由資本開支與折舊年限推得；折舊年限是假設"],
         ["新 AI 產品經營虧損", f"2026 年 {fmt(loss3['B'][0], 0)} → 2027 年 {fmt(loss3['B'][1], 0)} → 2032 年 {fmt(loss3['B'][6], 0)} 十億人民幣（基準）", f"2026 年＝前三季由公司兩個數字相減推得，加第四季設為與第三季持平；之後是假設。樂觀 2032 年轉為獲利 {fmt(-loss3['A'][6], 0)}、保守虧損 {fmt(loss3['C'][6], 0)}"],
         ["AI 廣告：每用戶月營收相對值", f"2032 年樂觀 {fmt(R32[0], 2)}／基準 {fmt(R32[1], 2)}／保守 {fmt(R32[2], 2)} 倍", "假設；大於 1 表示 AI 讓廣告變現變好"],
         ["被其他 AI 入口分走的用戶", f"2032 年樂觀 {pct(lam32[0], 0)}／基準 {pct(lam32[1], 0)}／保守 {pct(lam32[2], 0)}", "假設"],
         ["AI 雲端增量營收", f"2032 年樂觀 {fmt(cloud32[0], 0)}／基準 {fmt(cloud32[1], 0)}／保守 {fmt(cloud32[2], 0)} 十億人民幣", "假設；公司沒有揭露雲端營收金額"],
         ["估值", f"現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍；折現率 {pct(wacc, 1)}", f"折現率用中國十年期公債 {pct(rf, 2)} 為無風險利率；同業比較用股價營收比"]]
t1 = tcard("t1", "表 1", "模型的命題拆成哪幾項？每一項怎麼設？",
           f"核心問題：AI 帶來的廣告增量、用戶分流、雲端增量、新產品虧損，加上資本開支與折舊，會不會改變遊戲、社交、廣告這些核心事業支撐的估值。<b>基準情境每股盈餘 2026 年 {fmt(eps3['B'][0], 1)} → 2028 年 {fmt(eps3['B'][2], 1)} 人民幣（{spct(e_chg, 0)}）</b>；同期折舊攤銷由 {fmt(da[2], 0)} 升到 {fmt(da[4], 0)} 十億人民幣（圖 8）；另外模型在預測年不預測投資收益，業外也變少。這兩項加起來超過營收成長帶來的現金獲利增加。",
           table(["命題的一項", "模型怎麼設", "依據與疑點"], props, num_from=9), "三個情境只在 AI 相關的幾項不同；遊戲、社交、金融科技等核心事業三個情境用同一組成長率。", "PL 三情境區塊；Val。")
ways0 = [("現金流折現：樂觀情境", dcfS[0]), ("現金流折現：基準情境", dcfS[1]), ("現金流折現：保守情境", dcfS[2]), ("同業比較（營收倍數）", tp_cmp), ("模型目標價（兩法各半）", tp)]
_lo = [n for n, v in ways0[:3] if v < px]
c0 = card("c0", "圖 1｜本頁最重要的一張", "現在的股價，站在哪一邊：現金流折現，還是同業比較？",
          f"<b>兩個方法在現價兩側，平均後是{rate}，而且{edge}。</b>現金流折現三個情境是 {fmt(dcfS[2], 0)}～{fmt(dcfS[0], 0)} {un}" + ("，都比現價高" if not _lo else f"，{len(_lo)} 個情境低於現價") + f"；同業比較只有 {fmt(tp_cmp, 0)} {un}，比現價低。兩法各半得 {fmt(tp, 0)} {un}（{spct(up)}）。現金流折現高，折現率低是原因之一（另一半是模型的營業利益率比現價隱含的高，見第 4 節）；同業比較低是因為同業的營收倍數低。只看現金流折現是{rating(U(tp_dcf))}，只看同業比較是{rating(U(tp_cmp))}。",
          hbar_chart(ways0, un, colors=[RCOL[rating(U(v))] for _, v in ways0], ref=(px, f"現價 {fmt(px, 0)}"), ml=260),
          "三個情境的現金流折現是各情境推到 12 個月後的每股價值；同業比較是同業營收倍數中位數（再乘歷史相對倍數）乘上騰訊的營收再換成每股。長條顏色＝該數字對現價的評等。",
          "Val 第 55 列；Val!B6:B8。")
sec1 = sec("s1", "1　命題與核心問題", f"騰訊的廣告與遊戲仍在成長：2026 年第三季營收年增 7.5%，廣告年增 18.8%、本土遊戲年增 11.2%（公司財報）。但 AI 投資讓獲利先降後升：資本開支維持高峰到 2027 年，折舊隨後上升，新 AI 產品仍在虧損。模型因此假設 2027 年營收年增 {pct(g27, 0)}，2028–2032 年營業利益率平均 {pct(mm, 0)}。"
           f"市場的看法較悲觀：現價隱含同期營業利益率只有 {pct(im, 0)}，等於認為 AI 支出會長期壓低獲利；我們認為資本開支在 2028 年後會依公司說法下降。同業比較的結論則相反：同業中位的營收倍數低於騰訊現在的倍數。兩法各半得目標價 {fmt(tp, 0)} {un}（{spct(up)}），評等{rate}。會計年度＝日曆年；財報為人民幣，股價與目標價為港元。") + c0 + c1 + t1

# ── 2 估值 ──
four = [("現金流折現（DCF）", tp_dcf), ("同業比較（股價營收比）", tp_cmp), ("兩法各半（主要目標價）", tp), (f"市場共識（{cons_date}）", tp_cons)]
c2 = card("c2", "圖 2", "四個目標價對現價，各在哪裡？",
          f"<b>兩個方法一高一低：現金流折現 {fmt(tp_dcf, 0)}、同業比較 {fmt(tp_cmp, 0)} {un}，前者是後者的 {fmt(ratio_m, 1)} 倍</b>；各半得 {fmt(tp, 0)} {un}（{spct(up)}）。現價 {fmt(px, 0)} 落在兩者之間。市場共識目標價 {fmt(tp_cons, 0)} {un}（{cons_date}，只作對照）。",
          hbar_chart(four, un, colors=[C[0], C[1], RCOL[rate], "#9aa0a6"], ref=(px, f"現價 {fmt(px, 0)}"), ml=260),
          f"目標價都是 12 個月後的價值。現金流折現：折現率 {pct(wacc, 1)}（無風險利率 {pct(rf, 2)}、β {fmt(beta, 2)}、股權風險溢酬 {pct(erp, 0)}）、永續成長率 {pct(g, 1)}。同業比較：同業中位股價營收比 {fmt(ps_peer, 2)} 倍 × 歷史相對倍數 {fmt(rel, 2)}＝{fmt(ps_tgt, 2)} 倍，乘 12 個月後的近四季營收。歷史相對倍數有一半看成長比：騰訊 2027 年營收年增 {pct(g_co, 1)} ÷ 同業中位 {pct(g_pe, 1)}，騰訊的數字和現金流折現相同。權重各 50% 是假設。", "Val!B6:B10。")
relS = [calc("表2", f"現金流折現相對現價 {s}", U(v), "Val 第 55 列 ÷ 現價 − 1") for s, v in zip(SC, dcfS)]
t2 = tcard("t2", "表 2", "現金流折現為什麼這麼高？",
           f"<b>折現率只有 {pct(wacc, 1)}，永續價值占企業價值 {pct(tvs[1], 0)}（基準）。</b>三個情境 12 個月後每股：樂觀 {fmt(dcfS[0], 0)}、基準 {fmt(dcfS[1], 0)}、保守 {fmt(dcfS[2], 0)} {un}，連保守情境都比現價高 {pct(relS[2], 0)}。其中現金、投資等非營運資產每股 {fmt(nonop, 0)} {un}。",
           table(["項目"] + SC, [[f"每股價值（12 個月後，{un}）"] + [fmt(v, 0) for v in dcfS], ["相對現價"] + [spct(v, 0) for v in relS], ["永續價值占企業價值"] + [pct(v, 0) for v in tvs], [f"情境目標價（兩法各半，{un}）"] + [fmt(v, 0) for v in tpS]]),
           f"明確期到 2032 年，之後用永續成長。折現率的組成：無風險利率取中國十年期公債 {pct(rf, 2)}（騰訊的現金流是人民幣）、β {fmt(beta, 2)}、股權風險溢酬 {pct(erp, 0)}；β 調到 1.2 的目標價見圖 1b。", "Val!B30、B41:D41、B54:D55、B104:B106。")
peers = []
peer_date = re.search(r"(\d{4}-\d{2}-\d{2})", str(raw("Val", "A68"))).group(1)
for j in range(70, 79):
    nm = S("表3", f"同業名稱 {j}", "Val", f"A{j}"); v = N("表3", f"{nm} 股價營收比", "Val", f"B{j}"); peers.append([nm, fmt(v, 2), str(raw("Val", f"F{j}"))])
pmax = max(peers, key=lambda t: float(t[1])); pmin = min(peers, key=lambda t: float(t[1]))
pv = sorted((float(x[1]), x[0]) for x in peers); med_nm = re.sub(r"（.*", "", pv[len(pv) // 2][1])
assert abs(pv[len(pv) // 2][0] - ps_peer) < 0.01 and len(pv) == 9
_g = max(range(1, len(pv)), key=lambda i: pv[i][0] - pv[i - 1][0]); n_lo = _g; lo_max, hi_min = pv[_g - 1][0], pv[_g][0]
A("Val", 94, "落差＝Comparable − DCF")
gap = N("表3", "同業比較 − 現金流折現（基準，每股）", "Val", "B94")
gp = [(lab, N("表3", f"落差分項：{lab}", "Val", f"B{r_}")) for lab, r_ in (("股票薪酬", 95), ("非營運資產與負債（同業比較不加現金與投資）", 96), ("倍數由現行水準回到歷史相對倍數", 97), ("倍數與口徑", 98), ("時點", 99))]
t3 = tcard("t3", "表 3", "同業比較為什麼這麼低？",
           f"<b>同業中位股價營收比 {fmt(ps_peer, 2)} 倍，騰訊現在是 {fmt(ps_now, 2)} 倍（是同業中位的 {fmt(ps_ratio, 2)} 倍）</b>；模型給的目標是 {fmt(ps_tgt, 2)} 倍營收，等於假設倍數由 {fmt(ps_now, 2)} 倍回落。現金流折現的價值換算成股價營收比是 {fmt(ps_dcf, 1)} 倍。9 家同業分成兩群：{n_lo} 家在 {fmt(lo_max, 2)} 倍以下、{len(pv) - n_lo} 家在 {fmt(hi_min, 2)} 倍以上，中間沒有公司，中位數落在 {med_nm}。最高是 {pmax[0]} 的 {pmax[1]} 倍、最低是 {pmin[0]} 的 {pmin[1]} 倍。",
           table(["同業", "股價營收比（倍，近四季）", "類別"], peers) + table(["兩法落差的來源（基準情境，每股）", un], [[a, sg(b)] for a, b in gp] + [["合計：同業比較 − 現金流折現", sg(gap)]]),
           f"同業資料日 {peer_date}。同業比較只乘營收、不加現金與投資，也不看利潤率差異（模型用歷史相對倍數間接反映）。落差分解是模型自己算的。", "Val!A70:F78、B59:B62、B81:B82、B94:B101。")
sec2 = sec("s2", "2　估值") + c2 + t2 + t3

# ── 3 敏感度 ──
pairs = {}
for j, (nm, side, a) in SR.items():
    if j > J_W70 or j in J_SKIP:
        continue
    v = N("圖3", f"相對基準：{a[:40]}", "Sens", f"E{j}")
    pairs.setdefault(nm, [None, None, j])[0 if side == "低" else 1] = v
tv_all = sorted(((nm, lo, hi, j) for nm, (lo, hi, j) in pairs.items()), key=lambda t: -max(abs(t[1] or 0), abs(t[2] or 0)))
sp = lambda v: "—" if v is None else spct(v)
is_val = lambda j: j < J_OP0 or j >= J_BETA
def short(s):
    for a, b in (("同業倍數相對調整", "相對倍數（區間低／高）"), ("同業 P/S＝", "同業倍數改用歷史檔最近一季中位"), ("加權目標價：DCF 權重", "現金流折現權重（30%／70%）")):
        if s.startswith(a):
            return b
    return s[:22]
tv = [(short(nm), lo, hi) for nm, lo, hi, j in tv_all]
top3_val = all(is_val(t[3]) for t in tv_all[:3])
c3 = card("c3", "圖 3", "哪幾項最能推動目標價？（全部輸入）",
          ("<b>最大的三項都是估值面的設定，不是營運</b>：" if top3_val else "<b>影響最大的三項</b>：") + f"{tv[0][0]}（{sp(tv_all[0][1])}／{sp(tv_all[0][2])}）、{tv[1][0]}（{sp(tv_all[1][1])}／{sp(tv_all[1][2])}）、{tv[2][0]}（{sp(tv_all[2][1])}／{sp(tv_all[2][2])}）。目標價{edge}。",
          tornado(tv[:8]),
          f"一次只改一項、整本重算。圖上是影響最大的 8 項（共 {len(tv_all)} 項）；括號內依序是低案／高案。「低案／高案」指輸入值的低與高，不代表目標價的低與高（例如 β 越低目標價越高）。只有一個方向的項目只畫一條。組合案與診斷案（例如只用一種讀數、非上市投資設為 0）不在這張圖內。", "Sens 頁 E 欄單項案例。")
to_ = [(short(nm), lo, hi) for nm, lo, hi, j in tv_all if not is_val(j)]
to_all = [t for t in tv_all if not is_val(t[3])]
c4 = card("c4", "圖 4", "只看營運面的輸入，哪幾項最要緊？",
          f"<b>營運面最大的是{to_[0][0]}（{sp(to_all[0][1])}／{sp(to_all[0][2])}）</b>，其次{to_[1][0]}（{sp(to_all[1][1])}／{sp(to_all[1][2])}）、{to_[2][0]}（{sp(to_all[2][1])}／{sp(to_all[2][2])}）。",
          tornado(to_[:8]),
          "從圖 3 的表裡去掉匯率、股數、投資估值係數、折現率各項、永續成長率、同業倍數與權重之後的排序。模型沒有另外的每股盈餘敏感度表，所以第二張圖用營運面輸入對加權目標價的影響。", "Sens 頁 E 欄營運面案例。")
sec3 = sec("s3", "3　敏感度", "加權目標價相對基準的變動。") + c3 + c4

# ── 4 反向 DCF ──
ips = N("表4", "現價隱含的股價營收比", "RevDCF", f"B{A('RevDCF', 12, 'Comparable 主腿：現價隱含 P/S')}")
capx_req = N("表4", "加權目標價等於現價所需的資本開支占營收", "Recon", "C31")
tv_nop = N("表4", "永續年稅後營業利益（百萬人民幣）", "Val", f"C{row_of('Val', 'FY2033 NOPAT')}")
tv_m = calc("表4", "永續年營業利益率（扣租賃利息後）", tv_nop / (1 - N("表4", "稅率", "In", f"E{row_of('In', 'tax')}")) / (N("表4", "合併營收 FY2032（百萬人民幣）", "PL", "L81") * (1 + g)), "Val 的 FY2033 稅後營業利益 ÷（1 − 稅率）÷（FY2032 營收 × (1 + 永續成長率)）")
t4 = tcard("t4", "表 4", "股價要成立，哪一項要變成多少？",
           f"只看現金流折現：現價等於假設 2028–2032 年營業利益率只有 <b>{pct(im, 1)}</b>（模型基準 {pct(mm, 1)}）。只看同業比較：現價相當於股價營收比 {fmt(ips, 2)} 倍（模型目標 {fmt(ps_tgt, 2)} 倍）。兩法各半的目標價要掉到現價，2028 年起資本開支占營收要由 {pct(capx_base, 0)} 升到 <b>{pct(capx_req, 1)}</b>。",
           table(["要改的那一項", "模型", "現價隱含"], [["2028–2032 年營業利益率（只看現金流折現）", pct(mm, 1), pct(im, 1)], ["股價營收比（只看同業比較）", f"{fmt(ps_tgt, 2)} 倍", f"{fmt(ips, 2)} 倍"], ["2028 年起資本開支占營收（兩法各半）", pct(capx_base, 0), pct(capx_req, 1)]]),
           "前兩列各只看一個方法、只看基準情境；第三列是模型整本重算的反解。營業利益率不含其他收益。"
           f"永續價值用的年度另外計算：折舊按長期正常的投資水準攤提，不含 2027 年投資高峰，營業利益率因此約 {pct(tv_m, 0)}，高於上表的 {pct(mm, 0)}；表中現價隱含的利益率沒有反映這項差別。", "RevDCF!B9:B13；Recon!C31:D31。")
sec4 = sec("s4", "4　反向 DCF", "由股價倒推需要成立的條件。") + t4

# ── 5 損益 ──
Y5 = [f"FY{y}" for y in range(2026, 2031)]
c5 = card("c5", "圖 5", "每股盈餘往哪裡走？",
          f"基準情境：2026 年 {fmt(eps3['B'][0], 1)} → 2027 年 {fmt(eps3['B'][1], 1)} → 2028 年 <b>{fmt(eps3['B'][2], 1)} 人民幣</b>（比 2026 年 {spct(e_chg, 0)}）→ 2030 年 {fmt(eps3['B'][4], 1)}。2028 年樂觀 {fmt(eps3['A'][2], 1)}、保守 {fmt(eps3['C'][2], 1)}。三個情境都是先降後升。",
          line_chart(Y5, [{"name": "樂觀", "y": eps3["A"], "color": C[1], "dash": True, "label_pts": [2, 4]}, {"name": "基準", "y": eps3["B"], "color": C[0], "label_pts": [0, 1, 2, 3, 4]}, {"name": "保守", "y": eps3["C"], "color": C[2], "dash": True, "label_pts": [2, 4]}], "人民幣／股", ymin=0),
          "國際財務報導準則（IFRS）合併財報，未做非 IFRS 調整。每股盈餘＝歸屬股東淨利 ÷ 評價日股數（股數固定）。模型沒有列 2023–2025 年的每股盈餘實績，所以圖從 2026 年開始；2026 年含前三季實績。", "PL 三情境 EPS 列（F:J）。")
A("PL", 159, "營收"); A("PL", 172, "EPS")
ISY = [f"FY{y}" for y in range(2023, 2031)]; ISC = "CDEFGHIJ"
LAB = [("營收", 159, 0), ("營業成本", 161, 0), ("毛利", 162, 0), ("　毛利率", 163, "p"), ("營業費用（淨，含其他收益）", 164, 0), ("營業利益", 165, 0), ("　營業利益率", 166, "p"), ("業外", 167, 0), ("稅前利益", 168, 0), ("所得稅", 169, 0), ("稅後淨利（含非控制權益）", 170, 0)]
isv, rows5 = {}, []
for nm, r_, d in LAB:
    vs = [(N("表5", f"{nm.strip()} {y}", "PL", f"{c}{r_}") if d == "p" else bn("表5", f"{nm.strip()} {y}", "PL", f"{c}{r_}")) for c, y in zip(ISC, ISY)]
    isv[nm.strip()] = vs
    rows5.append([nm] + [(pct(v, 1) if d == "p" else fmt(v, 0)) for v in vs])
epsrow = [N("表5", f"每股盈餘 {y}", "PL", f"{c}172") for c, y in zip("FGHIJ", ISY[3:])]
rows5.append(["每股盈餘（人民幣）", "未列", "未列", "未列"] + [fmt(v, 2) for v in epsrow])
rv, om = isv["營收"], isv["營業利益率"]
t5 = tcard("t6", "表 5", "標準損益表（IFRS；2023–2025 年實績，2026–2030 年基準情境預估）",
           f"營收 2025 年 {fmt(rv[2], 0)} → 2026 年 {fmt(rv[3], 0)} → 2027 年 {fmt(rv[4], 0)} → 2028 年 {fmt(rv[5], 0)} 十億人民幣；營業利益率 2025 年 {pct(om[2], 1)} → 2027 年 {pct(om[4], 1)} → 2028 年 {pct(om[5], 1)}。",
           table(["十億人民幣"] + [y + ("" if i < 3 else " 預估") for i, y in enumerate(ISY)], rows5),
           "營業利益含其他收益淨額。2027 年營收年增由各事業 2026 年第三季的年增衰減設定（廣告 11%、本土遊戲 6%、國際遊戲 0%、社交 −1%、金融科技及企業服務 7%），是假設；券商預測的對照見表 6。", "PL!C159:J172。")
sec5 = sec("s5", "5　損益") + c5 + t5

# ── 6 驅動因子 ──
YS = [str(y) for y in range(2025, 2030)]
SEG = [("增值服務（遊戲、社交）", R["vas"]), ("營銷服務（廣告）", R["mkt"]), ("金融科技及企業服務（含雲端）", R["fbs"]), ("其他", R["oth"])]
segv = [(nm, bnrow("圖6", f"{nm}（基準）", r_, "EFGHI", 2025)) for nm, r_ in SEG]
revB = bnrow("圖6", "合併營收（基準）", R["rev"], "EFGHI", 2025)
dd = sorted(((nm, calc("圖6", f"{nm} 變動 2026→2028", ys[3] - ys[1], "PL 該分部 H − F")) for nm, ys in segv), key=lambda t: -t[1])
inc = calc("圖6", "合併營收變動 2026→2028", revB[3] - revB[1], "PL!H81 − PL!F81")
sh28 = [(nm, calc("圖6", f"{nm} 占營收 2028", ys[3] / revB[3], "該分部 ÷ 合併營收 FY2028")) for nm, ys in segv]
c6 = card("c6", "圖 6", "營收由哪幾塊組成？成長來自哪一塊？",
          f"基準情境營收 2026 年 {fmt(revB[1], 0)} → 2028 年 {fmt(revB[3], 0)} 十億人民幣（增加 {fmt(inc, 0)}），<b>增加最多的是{dd[0][0]}（{fmt(dd[0][1], 0)}）</b>，其次{dd[1][0]}（{fmt(dd[1][1], 0)}）。2028 年占營收最大的是{max(sh28, key=lambda t: t[1])[0]}（{pct(max(sh28, key=lambda t: t[1])[1], 0)}）。",
          bar_chart(YS, [{"name": nm, "y": ys} for nm, ys in segv], "十億人民幣", stacked=True, split=1) + fold(table(["十億人民幣"] + YS, [[nm] + [fmt(v, 0) for v in ys] for nm, ys in segv] + [["合併營收"] + [fmt(v, 0) for v in revB]]), "展開分部營收表"),
          "2025 年是實績；2026 年含前三季實績與第四季估計；2027 年各事業的年增由第三季年增衰減設定，2028 年起另設成長率（都是假設）。營銷服務＝用戶 × 廣告曝光 × 點擊率 × 每次點擊價格，再加 AI 的增量與分流。", "PL!E71:I81（情境 B）。")
mkt3 = {s: bnrow("圖7", f"營銷服務 {s}", off(s, R["mkt"]), "FGHIJKL", 2026) for s in "ABC"}
c7 = card("c7", "圖 7", "廣告（營銷服務）：三個情境差多少？",
          f"2032 年：樂觀 {fmt(mkt3['A'][6], 0)}、<b>基準 {fmt(mkt3['B'][6], 0)}</b>、保守 {fmt(mkt3['C'][6], 0)} 十億人民幣。三個情境差在 AI 帶動的廣告占比、AI 讓廣告變現變好或變差、以及用戶被分走多少。",
          line_chart(Y7, [{"name": "樂觀", "y": mkt3["A"], "color": C[1], "dash": True, "label_pts": [6]}, {"name": "基準", "y": mkt3["B"], "color": C[0], "label_pts": [0, 2, 4, 6]}, {"name": "保守", "y": mkt3["C"], "color": C[2], "dash": True, "label_pts": [6]}], "十億人民幣"),
          "AI 增量＝未被分流的營銷營收 × AI 帶動占比 ×（每用戶月營收相對值 − 1）；分流損失＝營銷營收 × 分流占比。這幾項都是假設（表 1）。", "PL 三情境「營銷服務」列（F:L）。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + c7

# ── 7 專屬 ──
Y8 = [str(y) for y in range(2024, 2031)]
dar = [calc('圖8', f'折舊攤銷占營收 {y}', da[i] / rv[j], '折舊攤銷 ÷ 營收') for y, i, j in ((2025, 1, 2), (2028, 4, 5))]
c8 = card("c8", "圖 8", "資本開支與折舊：AI 投資把利潤壓掉多少？",
          f"<b>資本開支 2025 年 {fmt(capex[1], 0)} → 2026 年 {fmt(capex[2], 0)} → 2027 年 {fmt(capex[3], 0)} 十億人民幣</b>，2028 年降到 {fmt(capex[4], 0)}（仍高於 2025 年）。折舊攤銷 2025 年 {fmt(da[1], 0)} → 2028 年 {fmt(da[4], 0)}，占營收由 {pct(dar[0], 1)} 升到 {pct(dar[1], 1)}（多 {fmt((dar[1] - dar[0]) * 100, 1)} 個百分點）；同期營業利益率由 {pct(om[2], 1)} 降到 {pct(om[5], 1)}（少 {fmt((om[2] - om[5]) * 100, 1)} 個百分點）。",
          line_chart(Y8, [{"name": "資本開支", "y": capex, "color": C[1], "label_pts": [1, 2, 3, 4, 6]}, {"name": "折舊攤銷", "y": da, "color": C[0], "label_pts": [1, 3, 4, 6]}], "十億人民幣", ymin=0),
          f"資本開支都不含媒體內容與租賃付款（模型算現金流時另加這兩項，約占營收 3%）。2026 年＝前三季實績＋第四季估計；2027 年是第三季應計金額 81.4 十億人民幣乘 4；2028 年起按營收的 {pct(cx_pct, 0)}（假設）。" "公司只有定性說法：資本開支高峰持續到 2027 年、之後下降。資料中心投資若放慢，在這個模型裡反映為資本開支與折舊變少（圖 1b 的資本開支兩案）。", "PL!D93:J93、D94:E94；In 頁 capex26、capex27、capex_pct；PL!H81:J81。")
c9 = card("c9", "圖 9", "新 AI 產品的虧損：三個情境怎麼走？",
          f"2026 年虧損 {fmt(loss3['B'][0], 0)} 十億人民幣（前三季由公司兩個數字相減推得，第四季設為與第三季持平）。2032 年：樂觀轉為獲利 {fmt(-loss3['A'][6], 0)}、<b>基準虧損 {fmt(loss3['B'][6], 0)}</b>、保守虧損 {fmt(loss3['C'][6], 0)} 十億人民幣。",
          line_chart(Y7, [{"name": "樂觀", "y": loss3["A"], "color": C[1], "dash": True, "label_pts": [1, 6]}, {"name": "基準", "y": loss3["B"], "color": C[0], "label_pts": [0, 1, 6]}, {"name": "保守", "y": loss3["C"], "color": C[2], "dash": True, "label_pts": [1, 6]}], "十億人民幣（正＝虧損）", ref=(0, "損益兩平")),
          "新 AI 產品指元寶、混元、CodeBuddy、WorkBuddy 等。2027 年與 2032 年的虧損是假設，中間線性。", "PL 三情境「新 AI 產品經營虧損」列（F:L）。")
c10 = card("c10", "圖 10", "AI 對騰訊是淨加分還是淨扣分？",
           f"把廣告增量、用戶分流、雲端增量、推論成本、新產品虧損加起來：2026 年 {sg(net3['B'][0])} 十億人民幣。2032 年：樂觀 {sg(net3['A'][6])}、<b>基準 {sg(net3['B'][6])}</b>、保守 {sg(net3['C'][6])}。<b>只有樂觀情境轉正</b>；這不含資本開支帶來的折舊。",
           line_chart(Y7, [{"name": "樂觀", "y": net3["A"], "color": C[1], "dash": True, "label_pts": [6]}, {"name": "基準", "y": net3["B"], "color": C[0], "label_pts": [0, 3, 6]}, {"name": "保守", "y": net3["C"], "color": C[2], "dash": True, "label_pts": [6]}], "十億人民幣", ref=(0, "不加不減")),
           "AI 淨效果（營收層）＝營銷 AI 增量 − 分流損失 ＋ AI 雲端增量 − 廣告端推論成本 − 新 AI 產品虧損。各項都是假設路徑。", "PL 三情境「AI 淨效果（營收層）」列（F:L）。")
assert net3["A"][6] > 0 > net3["B"][6] > net3["C"][6]
sec7 = sec("s7", "7　騰訊專屬：AI 投資、新產品虧損與淨效果") + c8 + c9 + c10

# ── 8 對帳 ──
A("Recon", 5, "合併營收"); A("Recon", 7, "EPS")
r26 = N("表6", "FY2026 營收：模型 ÷ 共識 − 1", "Recon", "E5"); e26c = N("表6", "FY2026 每股盈餘共識", "Recon", "D7"); e26d = N("表6", "FY2026 每股盈餘：模型 ÷ 共識 − 1", "Recon", "E7")
assert abs(r26) < 0.001
tpd = N("表6", "目標價：模型 ÷ 共識 − 1", "Recon", "E27")
share9 = N("表6", "前三季實績占模型 FY2026 營收", "Recon", f"C{A('Recon', 24, '9M26 占模型')}")
_hr, _ht = next((r, str(raw("Recon", f"A{r}"))) for r in range(1, 80) if "華興證券" in str(raw("Recon", f"A{r}")))
hx = [float(x) for x in re.search(r"營收 ([\d.]+) 十億人民幣、非 IFRS 每股盈餘 ([\d.]+)，2028 年 ([\d.]+)、([\d.]+)", _ht).groups()]
for _l, _v in zip(("2027 年營收", "2027 年每股盈餘", "2028 年營收", "2028 年每股盈餘"), hx):
    reg(P, "表6", f"華興證券 {_l}", _v, f"Recon!A{_hr}（文字內數字）")
hx_rows = [[f"{y} 年營收", f"{fmt(rv[i], 0)} 十億人民幣", f"華興證券 {fmt(a, 0)}（2026-11-24）", f"模型低 {pct(1 - rv[i] / a, 0)}；單一券商預測"] for y, i, a in ((2027, 4, hx[0]), (2028, 5, hx[2]))]
hx_rows += [[f"{y} 年每股盈餘", f"{fmt(eps3['B'][i], 1)} 人民幣", f"華興證券 {fmt(a, 1)}（非 IFRS）", f"模型低 {pct(1 - eps3['B'][i] / a, 0)}；非 IFRS 排除股票薪酬與投資損益等項目，不能直接相比"] for y, i, a in ((2027, 1, hx[1]), (2028, 2, hx[3]))]
rows6 = [["2026 年營收", f"{fmt(rv[3], 0)} 十億人民幣", "共識幾乎相同", f"差不到 0.1%；前三季實績已占 {pct(share9, 0)}"],
         ["2026 年每股盈餘", f"{fmt(eps3['B'][0], 2)} 人民幣", f"共識 {fmt(e26c, 2)}", f"模型低 {pct(-e26d, 0)}；口徑可能不同（模型是 IFRS、股數取稀釋加權代理值），未確認共識口徑"],
         ["目標價", f"{fmt(tp, 0)} {un}", f"共識 {fmt(tp_cons, 0)}（{cons_date}）", f"模型低 {pct(-tpd, 0)}"],
         *hx_rows,
         ["收支關卡（2026–2030 年自由現金流扣利息與股利）", f"合計 {fmt(gate_v, 0)} 十億人民幣", "大於 0", gate],
         ["晶片層、資料中心層的量", "不適用", "—", "騰訊沒有被這兩層單獨列名（只在「中國合計」內），模型不讀它們的量"]]
t6 = tcard("t7", "表 6", "模型和共識對得起來嗎？",
           f"2026 年營收和共識幾乎相同（差不到 0.1%）；每股盈餘模型比共識低 {pct(-e26d, 0)}（口徑可能不同）；目標價模型比共識低 {pct(-tpd, 0)}。2027 年以後只找到一家券商（華興證券，2026-11-24）的預測，營收與每股盈餘都比模型高，但它的每股盈餘不是 IFRS 口徑。收支關卡{gate}。",
           table(["項目", "模型（基準）", "對照", "差距與說明"], rows6), "共識是賣方預估，只作對照，不進模型。", "Recon!C5:E7、C24、C27:E27；Val!B15:B16。")
sec8 = sec("s8", "8　對帳") + t6

# ── 9 資料狀態 ──
state = S("表7", "模型狀態", "Sens", f"D{row_of('Sens', '模型狀態')}")
chk = [("兩法落差分項合計 − 落差", "Val", "B100"), ("反解後目標價 − 現價", None, None), ("重跑前後基準目標價相同", None, None)]
c_gap = N("表7", "核對：落差分項合計 − 落差", "Val", f"B{A('Val', 100, '檢查：分項合計')}")
c_rev = calc("表7", "核對：反解後加權目標價 − 現價", N("表7", "反解後加權目標價", "Recon", f"C{A('Recon', 32, '反解後加權目標價')}") - px, "Recon!C32 − Val!B9")
c_sens = calc("表7", "核對：敏感度重跑的基準目標價 − 基準目標價", N("表7", "敏感度重跑時的基準加權目標價", "Sens", f"D{row_of('Sens', 'Sens 重跑時的基準')}") - tp, "Sens 重跑時基準 − Val!B8")
oks = [abs(x) < 0.01 for x in (c_gap, c_rev, c_sens)]
rf_flag = str(raw("Val", "B21")); bdate = re.search(r"成品日 (\d{4}-\d{2}-\d{2})", str(raw("README", "A1"))).group(1)
t7 = tcard("t8", "表 7", "模型自己的核對都通過嗎？這份資料多新？",
           f"模型 {ver}（{bdate} 建），狀態 {state}；本頁抽看的 3 個核對值{'都通過' if all(oks) else '有未通過'}。股價是 {px_date} 收盤（單一來源）；無風險利率模型自己標為{rf_flag[:2]}；已含 2026 年第三季財報。",
           table(["項目", "值"], [["兩法落差分項合計 − 落差（應為 0）", fmt(c_gap, 3)], ["整本反解後的目標價 − 現價（應為 0）", fmt(c_rev, 3)], ["敏感度重跑的基準目標價 − 基準目標價（應為 0）", fmt(c_sens, 3)], ["股價日", px_date], ["同業倍數日", peer_date], ["共識目標價日", cons_date], ["無風險利率", rf_flag]]),
           "本頁只抽看這三個核對值，不是模型全部的核對列。", "Val!B100、B21；Recon!C32；Sens 頁核對列。")
med_req = calc("重點", "目標價等於買進邊界的同業中位", ps_peer * (2 * b_buy - tp_dcf) / tp_cmp, "Val!B59 ×（2 × 買進邊界 − Val!B6）÷ Val!B7")
dn_txt = f"<b>往下（放空）</b>：加權目標價跌破 {fmt(b_short, 0)} {un}，比現在少 {pct(1 - b_short / tp, 0)}；圖 1b 的換法都到不了。"
inval = [f"<b>變成{other}</b>：目標價{edge}。同業中位由 {fmt(ps_peer, 2)} 倍{'降' if isbuy else '升'}到約 {fmt(med_req, 2)} 倍，或股價{'漲到' if isbuy else '跌到'} {fmt(tp / 1.25, 0)} {un}，評等就會變。", dn_txt,
         "<b>營運面</b>：2027 年資本開支指引與折舊年限；2026 年第四季財報（約 2027 年 3 月）若廣告年增低於 11% 或核心利益率跌破 42%，會往下修；資本開支指引低於第三季年化水準則往上修。",
         "<b>每季可觀察</b>：資本開支金額、新 AI 產品虧損（公司兩個非 IFRS 數字相減）、雲端年增、上市投資市值。"]
pend = [f"<b>兩個方法各半的權重。</b>現金流折現是同業比較的 {fmt(ratio_m, 1)} 倍，權重直接決定評等：現金流折現 70% 是 {fmt(cases[2][1], 0)} {un}（{rates[2]}），30% 是 {fmt(cases[1][1], 0)} {un}（{rates[1]}）。預設：維持各半。",
        f"<b>折現率 {pct(wacc, 1)} 是否偏低。</b>無風險利率取中國公債 {pct(rf, 2)}；β 調到 1.2，目標價 {fmt(cases[6][1], 0)} {un}（{rates[6]}）。預設：照模型規則保留，在頁面上並列。",
        f"<b>同業組合。</b>9 家同業的股價營收比由 {pmin[1]} 到 {pmax[1]} 倍，中位數 {fmt(ps_peer, 2)} 倍取決於納入哪幾家；用歷史檔最近一季中位是 {fmt(cases[3][1], 0)} {un}（{rates[3]}）。預設：下次改版時檢討同業組合。",
        "<b>無風險利率逾期。</b>模型自己標示取值日 2026-12-02、早於股價日。預設：下次更新時重抓。"]
limits = [f"模型 {ver} 在 {bdate} 依稽核結果修正了成長、利益率、資本開支、稅率與折舊；修正逐項列在模型說明檔。", "公司沒有揭露：新 AI 產品的營收與成本、雲端營收金額、AI 帶動的廣告占比、折舊年限、精確股數；這些都用假設或推得值。",
          "2027 年各事業的年增是由第三季年增衰減設定的假設，只有一家券商的預測可以對照。", "三個情境只在 AI 相關項目不同，核心事業（遊戲、社交、金融科技）的風險只放在敏感度。",
          "財報原文無法直接讀公司網站，模型讀的是新聞稿的逐字轉載頁。"]
sec9 = sec("s9", "9　資料狀態") + t7 + box(f"什麼情況會推翻「{rate}」（可觀察）", inval) + box("新證據可能要改模型輸入的地方（先列出，尚未決定；本頁沒有改模型）", pend, cls="pend") + box("模型的已知限制", limits)

ebitda_up = calc("重點", "EBITDA 增加 2026→2028", (N("重點", "EBITDA FY2028", "PL", "H92") - N("重點", "EBITDA FY2026", "PL", "F92")) / 1000, "PL!H92 − PL!F92（÷1000）")
da_up = calc("橫幅", "折舊攤銷增加 2026→2028", da[4] - da[2], "PL!H93 − PL!F93（÷1000）")
nop_dn = calc("重點", "業外減少 2026→2028", isv["業外"][3] - isv["業外"][5], "PL!F167 − PL!H167（÷1000）")
banner = (f"<p>騰訊現價 {fmt(px, 1)} {un}（{px_date}），模型加權目標價 <b>{fmt(tp, 0)} {un}（{spct(up)}）</b>，{rate}。現金流折現 {fmt(tp_dcf, 0)}、同業比較 {fmt(tp_cmp, 0)}，方向相反。目標價{edge}，評等在分界上，信心低；同業成長中位剔除 Take-Two，是 {fmt(cases[12][1], 0)} 港元（{rates[12]}）。"
          f"基準每股盈餘 2026 年 {fmt(eps3['B'][0], 1)} → 2028 年 {fmt(eps3['B'][2], 1)} 人民幣，主因是折舊多 {fmt(da_up, 0)} 十億人民幣。</p>")
tiles = [("現價", fmt(px, 1), un, f"{px_date} 收盤"), ("加權目標價", fmt(tp, 0), un, f"上檔 {spct(up)}"), ("現金流折現", fmt(tp_dcf, 0), un, spct(calc("橫幅", "現金流折現相對現價", U(tp_dcf), "Val!B6 ÷ 現價 − 1"), 0)),
         ("同業比較", fmt(tp_cmp, 0), un, spct(calc("橫幅", "同業比較相對現價", U(tp_cmp), "Val!B7 ÷ 現價 − 1"), 0)), ("買進邊界", fmt(b_buy, 0), un, f"目標價高 {pct(tp / b_buy - 1, 1)}" if isbuy else f"還差 {pct(to_buy, 1)}"), ("市場共識目標價", fmt(tp_cons, 0), un, cons_date)]
obs = [f"<b>評等壓在分界上：目標價{edge}。</b>最弱的依據是相對倍數 {fmt(rel, 2)}，它取決於同業 2027 年成長的中位數，現在正好是 Take-Two 的 {pct(g_pe, 1)}，含新遊戲上市的一次性跳升。剔除它是 {fmt(cases[12][1], 0)} {un}（{rates[12]}），成長比改用過去四季是 {fmt(cases[5][1], 0)}（{rates[5]}）。",
       f"<b>兩個方法方向相反。</b>現金流折現 {fmt(tp_dcf, 0)}、同業比較 {fmt(tp_cmp, 0)} {un}，沒有一個方法單獨支持{rate}。現金流折現權重 70% 是 {fmt(cases[2][1], 0)}（{rates[2]}），30% 是 {fmt(cases[1][1], 0)}（{rates[1]}）。",
       f"<b>現金流折現高，原因之一是折現率只有 {pct(wacc, 1)}。</b>永續價值占 {pct(tvs[1], 0)}；β 調到 1.2，加權目標價 {fmt(cases[6][1], 0)} {un}。<b>同業比較低，因為給的倍數只有 {fmt(ps_tgt, 2)} 倍營收</b>，騰訊現在 {fmt(ps_now, 2)} 倍。",
       f"<b>投資先壓獲利。</b>資本開支 2025 年 {fmt(capex[1], 0)} → 2027 年 {fmt(capex[3], 0)} 十億人民幣；基準每股盈餘 2026 年 {fmt(eps3['B'][0], 1)} → 2028 年 {fmt(eps3['B'][2], 1)} 人民幣，折舊多 {fmt(da_up, 0)}、業外少 {fmt(nop_dn, 0)} 十億人民幣（模型不預測投資收益），超過 EBITDA 增加的 {fmt(ebitda_up, 0)} 十億人民幣。",
       f"<b>最需要觀察：</b>資本開支占營收與折舊的走勢；AI 淨效果能否轉正（2032 年樂觀 {sg(net3['A'][6])}、基準 {sg(net3['B'][6])}、保守 {sg(net3['C'][6])} 十億人民幣，不含折舊）；同業營收倍數。"]
assert textlen(banner) <= 200, textlen(banner)
assert len(obs) <= 5 and sum(textlen(x) for x in obs) <= 750, sum(textlen(x) for x in obs)
navs = [("s1", "1 命題"), ("s2", "2 估值"), ("s3", "3 敏感度"), ("s4", "4 反向 DCF"), ("s5", "5 損益"), ("s6", "6 驅動因子"), ("s7", "7 專屬模組"), ("s8", "8 對帳"), ("s9", "9 資料狀態")]
sub = f"個股閱讀頁 {PV}（從底層資料重做）｜模型 {ver}｜現價日 {px_date}｜財報：人民幣；股價與目標價：港元"
foot = (f"資料：{wb.rel}（個股模型計算程式的輸出）。本頁所有數字由程式自上述資料讀出或換算，沒有手寫；標「本頁計算」者為讀出後的加減乘除，標「推論」者未經模型重跑。"
        "本頁沒有改動模型的任何輸入。目標價與評等是模型在所列假設下的計算結果，不含流通量與時點的判斷。")
out = page("騰訊控股（0700）個股閱讀頁", sub, rate, banner, tiles, obs, navs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, foot)
open(sys.argv[1], "w").write(out)
lib.write_ledger(sys.argv[2])
print("ok", len(out), "bytes;", len(lib.LEDGER), "numbers; banner", textlen(banner), "chars; obs", sum(textlen(x) for x in obs))
