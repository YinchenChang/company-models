# v0.5（2026-12-25）：2027 年營收、每顆售價係數、營業費用採公司 Q3 2026 法說（Interested-party／Derived）；同業博通、Marvell 換成財報後未來 12 個月 EPS。
# 數值在輸入表 amd/data/inputs/in.csv 與 build_amd.py（pg_*、同業表）；本檔只改 README 文字、版號與資料日期，不改任何計算。
import re
from openpyxl.styles import Alignment

VER, OLD, BUILT = "0.5", "0.4.11", "2026-12-25"
SHORT = "2027 年營收、售價係數與營業費用採公司 11 月 3 日法說；毛利率取公司參考點與 HBM 推得值的中間；同業倍數換成財報後預估"
NOTE = ("情境 B 的 2027 年改採公司 11 月 3 日法說。(1) 資料中心 CPU 年增 65% 改 100%（公司：伺服器營收翻倍）。"
        "(2) 每顆售價係數 1.0 改 1.12：由公司「資料中心占營收逾 80%」推得，不是查到的售價。"
        "(3) 營業費用增幅占營收增幅 0.656 改 0.50（財務長：不到營收增幅的一半）。"
        "(4) 毛利率：模型由 HBM 漲價推得 2027 年約 49%，公司參考點約 55%；採兩者中間約 52%（假設），2028、2029 年用同一做法。"
        "(5) 同業前瞻本益比五家都換成財報後的未來 12 個月 EPS，中位數（博通）23.0 倍降到 18.7 倍。"
        "(6) 同業比較的 12 個月從目標時點起算，按現價日自動分到各年度；前版固定從 2027 年 11 月起算。"
        "(7) 共識更新到財報後：FY2027 EPS 15.76 改 17.65、FY2026 EPS 7.59 改 8.08、目標價 637.61 改 646.19")


def lit(t):
    t = t.replace('"', '""')
    return "&".join('"' + t[i:i + 200] + '"' for i in range(0, len(t), 200)) or '""'


def lab(ws, p, start=1):
    return next(r for r in range(start, ws.max_row + 1) if str(ws.cell(r, 1).value or "").startswith(p))


def apply(wb):
    RD, SE, V, P, RC, H = (wb[n] for n in ("README", "Sens", "Val", "PL", "Recon", "Hist"))
    a1 = RD["A1"].value
    assert isinstance(a1, str) and f"模型 v{OLD}（" in a1, a1[:120]
    RD["A1"].value = a1.replace(f"模型 v{OLD}（", f"模型 v{VER}（", 1).replace(f"build_id amd-v{OLD}-", f"build_id amd-v{VER}-", 1) + "&" + lit(f"；v{VER}（{BUILT}）：{SHORT}")
    rb = lab(SE, "build_id（README、Sens、HTML"); bid = str(SE.cell(rb, 4).value)
    assert bid.startswith(f"amd-v{OLD}-"), bid
    SE.cell(rb, 4).value = bid.replace(f"amd-v{OLD}-", f"amd-v{VER}-", 1)
    vr = lab(RD, f"v{OLD}（"); old = RD.cell(vr, 1).value
    end = RD.max_row + 1
    RD.cell(end, 1, old).alignment = Alignment(wrap_text=True, vertical="top")
    RD.cell(vr, 1).value = f"v{VER}（{BUILT}）：{NOTE}"
    hb = lab(H, "h_built"); assert H.cell(hb, 3).value == "=DATE(2026,12,16)", H.cell(hb, 3).value
    H.cell(hb, 3).value = "=DATE(2026,12,25)"

    # ---- 現行說明列：照列首找，改寫 ----
    def setr(prefix, text, start=1):
        r = lab(RD, prefix, start); RD.cell(r, 1).value = text; return r
    def sub(prefix, pairs, start=1):
        r = lab(RD, prefix, start); v = RD.cell(r, 1).value
        for a, b in pairs:
            assert a in v, (prefix, a); v = v.replace(a, b)
        RD.cell(r, 1).value = v; return r
    rcr = lambda p: lab(RC, p)
    dc, dcs, gmr, gma = rcr("FY2027 資料中心營收 vs 公司"), rcr("FY2027 資料中心占營收"), rcr("FY2027 毛利率 vs 公司參考點"), rcr("FY2027 毛利率 vs FY2026 錨點")
    gpu, gw = rcr("FY2027 資料中心 GPU 營收"), rcr("FY2027 AMD 認列顆數 ÷ 每 GW")
    tp, up = f"Val!B{lab(V, '目標價（DCF 與 Comparable 加權）')}", f"Val!B{lab(V, '上檔空間：加權目標價')}"
    dcf = f"Val!B{lab(V, 'DCF 目標價（情境加權）')}"
    pct = '"+0.0%;-0.0%"'
    setr("核心問題：以市場層顆數推得", "核心問題：公司說 2027 年總營收年增逾八成、資料中心占八成以上，v0.5 起情境 B 照這個下緣做；問題變成這些營收能留下多少毛利，以及 2028 年之後還能不能成長。")
    sub("命題 4：" if False else '="命題 4：', [("差距來自顆數、售價還是毛利率", "差距主要在毛利率與 2028 年後的成長")])
    setr("命題 1：大單放量後", "命題 1：照公司 2027 年的營收說法，資料中心做到多大，其中 GPU 與 CPU 各多少。")
    for r in range(1, RD.max_row + 1):   # 沿革以外的列：舊的售價係數說法
        v = RD.cell(r, 1).value
        if isinstance(v, str) and r < lab(RD, "本版要點與版本沿革"):
            for a, b in [("GPU 認列售價延續 FY2026 校準（世代售價係數 1.0）", "2027 年營收採公司說法（世代售價係數 1.12 由此推得）"), ("FY2027 起沿用（世代售價係數 1.0）可能低估 MI450 的售價提升", "世代售價係數 1.12 由公司營收說法推得，不是查到的售價")]:
                v = v.replace(a, b)
            RD.cell(r, 1).value = v
    # 重點 1：兩個方法一低一高
    r = lab(RD, '="重點 1：加權目標價約'); v = RD.cell(r, 1).value
    a, b = v.index("」。大下檔主要來自 DCF："), v.index("DCF 偏低有兩個來源：")
    RD.cell(r, 1).value = (v[:a] + f'」。兩個方法方向相反：DCF（"&TEXT({dcf},"0.00")&"）比現價"&IF({dcf}<px,"低 ","高 ")&TEXT(ABS({dcf}/px-1),"0%")&"，相對倍數調整後的 Comparable（"&TEXT(tp_comp_adj,"0.00")&"）比現價"&IF(tp_comp_adj<px,"低 ","高 ")&TEXT(ABS(tp_comp_adj/px-1),"0%")&"，各半加權。' + v[b:])
    r = lab(RD, '="重點 3：單一輸入中影響最大'); v = RD.cell(r, 1).value
    pg, a1_, u, wta = re.findall(r"Sens!([HIJ]\d+)", v)[:4]
    ch, cl = lab(SE, "資料中心 CPU 成長 高"), lab(SE, "資料中心 CPU 成長 低")
    b = v.index("改用 Wattonomics")
    RD.cell(r, 1).value = (f'="重點 3：一次動一個輸入（Sens 頁，情境 B）時，FY2028 EPS 變動最大的是資料中心 CPU 成長：只做到低值（FY2027 +40%）時 "&TEXT(Sens!J{cl},{pct})&"；其次是世代售價係數提高到隨 HBM 容量加價 "&TEXT(Sens!{pg},{pct})&"、顆數 ×1.2 "&TEXT(Sens!{u},{pct})&"、HBM 漲價全由 AMD 吸收 "&TEXT(Sens!{a1_},{pct})&"。' + v[b:])
    # 命題回覆
    r = lab(RD, '="資料中心營收能否「2027 年逾一倍」')
    RD.cell(r, 1).value = (f'="資料中心營收能否「2027 年逾一倍」？答：情境 B 可以，因為 v0.5 起直接採公司說法的下緣，這不是獨立驗證。FY2027 資料中心營收 "&TEXT(Recon!E{dc},"0.0")&"（十億美元），比 FY2026 的兩倍（"&TEXT(Recon!B{dc},"0.0")&"）高 "&TEXT(Recon!F{dc},"0.0%")&"，占總營收 "&TEXT(Recon!E{dcs},"0%")&"；'
                           f'其中 GPU "&TEXT(Recon!E{gpu},"0.0")&"，認列顆數約 "&TEXT(Recon!E{gw},"0.0")&" GW。公司不拆分 GPU 與 CPU，這個拆分是推得的。情境 C 不採公司說法，資料中心 "&TEXT(Recon!G{dc},"0.0")&"。"')
    r = lab(RD, '="毛利率守得住多少'); v = RD.cell(r, 1).value
    v = v.replace(f"Recon!C{gma}", f"Recon!E{gma}").replace(f"Recon!D{gma}", f"Recon!F{gma}")
    for x, y in (("原因是毛利率較低的 GPU（假設", "主要原因是 HBM 漲價；毛利率較低的 GPU（假設"), ("）占比上升與 HBM 漲價。", "）占比上升只占小部分。")):
        assert v.count(x) == 1, x; v = v.replace(x, y)
    a = '敏感度以情境 B 為基準'; assert a in v
    RD.cell(r, 1).value = v.replace(a, f'公司沒有給 2027 年數字，財務長只說第四季（指引約 "&TEXT(Recon!B{gmr},"0%")&"）是好的參考點；基準取這個參考點與模型推得值的中間，兩端的目標價見 Sens 業務主因表。' + a, 1)
    e27 = rcr("FY2027 EPS vs 共識（Yahoo"); r = lab(RD, '="EPS 撐得住現價嗎'); v = RD.cell(r, 1).value
    v = v.replace(f'FY2027 EPS "&TEXT(Recon!C{e27}', f'FY2027 EPS（情境 B）"&TEXT(Recon!E{e27}').replace(f"Recon!D{e27}", f"Recon!F{e27}").replace("，兩來源差距大）", "）")
    a = v.index("差距來源（Sens 頁")
    gh = lab(SE, "GPU 毛利率 高")
    RD.cell(r, 1).value = v[:a] + (f'差距來源（Sens 頁，情境 B 的 FY2028 EPS）：世代售價係數提高 "&TEXT(Sens!{pg},{pct})&"、2028 年後 CPU 成長較高 "&TEXT(Sens!J{ch},{pct})&"、顆數 ×1.2 "&TEXT(Sens!{u},{pct})&"、GPU 毛利率提高到 55% "&TEXT(Sens!J{gh},{pct})&"；這些是一次動一個輸入的測試，不是撐住現價所需的門檻。"')
    sub("毛利率：GPU 毛利率", [("HBM 價格（markets/memory 2027 +100%）。", "HBM 價格（markets/memory 2027 +100%），推得值再與公司參考點取中間（gm_w 0.5，假設）。")])
    sub("世代售價係數（pg_*，Analogy）", [("Analogy", "Derived：由公司營收說法推得")])
    sub("資料中心 CPU 成長（g_cpu27 Derived", [("g_cpu27 Derived", "g_cpu27 公司說法")])
    # 資料基準日表：跟著每週換價的股價日
    r = lab(RD, "資料基準日（as_of）："); RD.cell(r, 1).value = '="資料基準日（as_of）："&TEXT(h_asof,"yyyy-mm-dd")&"（現價日）。市場資料與基準日相差超過 2 個交易日標「逾期」；最近一次財報（3Q26，2026-11-03）前的共識標「財報前，只作歷史對照」（原則 15）。"'
    n = 0
    for q in range(r + 1, lab(RD, "主要失效條件（可觀察", r)):
        if RD.cell(q, 2).value == "2026-11-20": RD.cell(q, 2).value = '=TEXT(h_asof,"yyyy-mm-dd")'; n += 1
        c = RD.cell(q, 3)
        if isinstance(c.value, str): c.value = c.value.replace('DATEVALUE("2026-11-20")', "h_asof")
    assert n == 2, n
    sub("說明：rf、同業前瞻 EPS 與相對倍數資料逾期", [("rf、同業前瞻 EPS 與相對倍數資料逾期", "rf 與相對倍數歷史資料逾期"), ("同業 P/E 已以 2026-11-20 收盤換算", "同業 P/E 每週以最新收盤換算；五家的前瞻 EPS 都是財報後的共識")], r)
    return f"v05_post：README!A{vr} 改本版要點，前版移 A{end}"
