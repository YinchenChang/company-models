"""伺服器代工個股閱讀頁共用程式 v1.0（鴻海、廣達、緯穎、緯創；從底層資料重做；重點優先、明細收合）。
資料：company-models <公司>/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
這一族的 AI 伺服器營收＝部署 GW × 每 GW 整櫃價值 × 公司有效份額 ×（1 − 客供比例）。
用法：python3 odm.py <代號> 輸出.html 清單.json"""
import sys
from hwfam import *


def _gapdn(m):
    """到下一級評等邊界，加權目標價要少的比例（登錄為本頁計算）。"""
    return m.calc("重點觀察", f"到{m.dn_b[0]}邊界的目標價變動", 1 - m.dn_b[1] / m.tp, f"{m.dn_b[0]}邊界目標價 ÷ {m.tp_cell} − 1")


def _why_quanta(m):
    t = "AI 伺服器已占營收近七成，現價仍" + ("低於保守情境的現金流價值" if m.px < m.dcfS[2] else m.pos()[0]) + "。"
    if m.dn_b:
        x = _gapdn(m)
        vol = any(a.startswith("量：") and r_ == m.dn_b[0] for a, v, r_ in m.flips)
        if x < 0.05 and m.rate == "買進":
            t += f"但評等離{m.dn_b[0]}邊界只差目標價 {pct(x, 1)}" + ("，量換低就變" + m.dn_b[0] if vol else "") + "。"
    if m.rate == "中立" and m.up_b and m.up_b[1] / m.tp - 1 < 0.05:
        ups = [a.split("：")[-1].replace("（高案）", "") for a, v, r_ in m.flips if r_ == m.up_b[0] and a.endswith("（高案）")]
        t = (f"把握低：離{m.up_b[0]}線只差目標價 {pct(m.calc('重點觀察', f'到{m.up_b[0]}邊界的目標價變動', m.up_b[1] / m.tp - 1, f'{m.up_b[0]}邊界目標價 ÷ {m.tp_cell} − 1'), 1)}"
             + ("，" + "、".join(ups[:2]) + f"{'任一項' if len(ups) > 1 else ''}照較高的假設就會變{m.up_b[0]}" if ups else "") + "，所以「中立」和「" + m.up_b[0] + "」都站得住。" + t)
        e = m.summ("重點觀察", "B", "EPS", "EFG")
        if e[0] > e[1] > e[2]:
            t += f"擋住買進的是 2027 年以後：基準每股盈餘 2027 年 {fmt(e[0], 1)}、2028 年 {fmt(e[1], 1)}、2029 年 {fmt(e[2], 1)} 元，一路往下。"
    t += "⁠2027 年 AI 伺服器成長與利潤率參照公司 11 月法說（營收高雙位數成長），不是獨立推導；2028 年起份額能留住多少是假設，" + ("留不住就變中立。" if m.rate == "買進" else "留不住，目標價會再低。")
    return t


def _dcf_cmp(m):
    """兩個方法各比現價高（低）多少；登錄為本頁計算。"""
    a = m.calc("重點觀察", "現金流折現相對現價", m.tp_dcf / m.px - 1, f"現金流折現目標價 ÷ {m.px_cell} − 1")
    b = m.calc("重點觀察", "同業比較相對現價", m.tp_cadj / m.px - 1, f"同業比較目標價 ÷ {m.px_cell} − 1")
    return a, b


def _own10(m):
    return m.N("重點觀察", "本公司十年前瞻本益比中位數", "Val", f"B{m.r('Val', '本公司 10 年中位數（納入值）')}")


def _why_wistron(m):
    a, b = _dcf_cmp(m)
    pe = m.calc("重點觀察", "現價 ÷ 2027 年每股盈餘", m.px / m.summ("重點觀察", "B", "EPS")[2], "現價 ÷ PL 摘要 EPS FY2027")
    wy = m.blk("重點觀察", "B", "緯穎對歸屬母公司淨利的貢獻 ÷ 歸屬母公司淨利")
    return (f"AI 伺服器出貨在放大（10、11 月營收已用進第四季），而現價只有 2027 年每股盈餘的 {fmt(pe, 1)} 倍，低於緯創自己十年的中位數 {fmt(_own10(m), 1)} 倍。"
            f"現金流折現比現價{'高' if a >= 0 else '低'} {pct(abs(a), 0)}（已按緯穎模型的價值扣掉緯穎的外部股東），同業比較{'高' if b >= 0 else '低'} {pct(abs(b), 0)}，兩個方法方向一致。2027 年淨利有 {pct(wy[1], 0)} 來自緯穎，所以緯穎份額上升的假設在這裡也很關鍵。")


def _why_foxconn(m):
    a, b = _dcf_cmp(m)
    pe = m.calc("重點觀察", "現價 ÷ 2027 年每股盈餘", m.px / m.summ("重點觀察", "B", "EPS")[2], "現價 ÷ PL 摘要 EPS FY2027")
    return (f"看多靠的是獲利成長，不是本益比回升：現價是 2027 年每股盈餘的 {fmt(pe, 1)} 倍，和鴻海自己十年的中位數 {fmt(_own10(m), 1)} 倍差不多。2027 年的成長來自 AI 機櫃出貨，對齊公司指引後打折。"
            f"現金流折現比現價{'高' if a >= 0 else '低'} {pct(abs(a), 0)}，同業比較{'高' if b >= 0 else '低'} {pct(abs(b), 0)}；前者大得多，因為折現率只有 {pct(m.wacc, 1)}；" + (f"只看同業比較，評等是{rating(b)}，不是{m.rate}。" if rating(b) != m.rate else f"只看同業比較，評等也是{m.rate}。"))


def _why_wiwynn(m):
    a, b = _dcf_cmp(m)
    s = m.blk("重點觀察", "B", "緯穎有效份額", nth=1); import rerun, stocklib
    nt = m.calc("重點觀察", "份額不隨 ASIC 放大的加權目標價", rerun.load("wiwynn", m.tp, stocklib.judge)["notilt"]["tp"], "整本重算：ASIC 傾斜係數設為 1")
    return (f"模型假設 2027 年客戶自研晶片（ASIC）的出貨成長快過 GPU，讓緯穎的份額由 {pct(s[0], 1)} 升到 {pct(s[1], 1)}，每股盈餘因此大增；2028 年之後持平。這個份額假設是看多的主因：份額不跟著自研晶片放大時，目標價是 {fmt(nt, 0)} 元（{spct(m.U(nt))}，{rating(m.U(nt))}，另行試算）。"
            f"現金流折現比現價{'高' if a >= 0 else '低'} {pct(abs(a), 0)}，同業比較{'高' if b >= 0 else '低'} {pct(abs(b), 0)}。")


CFG = {
    "foxconn": dict(name="鴻海", why=_why_foxconn, share_note="2026 年用公司營收與 AI 占比校準（AI 占比含假設）；2027 年起乘上公司指引加成 1.15（假設，對齊公司「2027 年 AI 機櫃出貨高雙位數成長」與市占五成目標，不是獨立推導）", watch_top="公司 2027 年 AI 機櫃出貨指引有沒有兌現、雲端網路占營收比重、毛利率。", title="鴻海精密", code="2317", glob="foxconn/dist/*鴻海個股模型_v*.xlsx", share="鴻海有效份額", ai="AI 伺服器營收", rev="營收",
                    seg=[("AI 伺服器", "AI 伺服器營收", "blk"), ("雲端網路（不含 AI 伺服器）", "雲端網路非 AI", "blk"), ("消費智能（手機等）", "消費智能（", "blk"), ("電腦終端", "電腦終端", "blk"), ("元件及其他", "元件及其他", "blk")]),
    "quanta": dict(name="廣達", why=_why_quanta, title="廣達電腦", code="2382", glob="quanta/dist/*廣達個股模型_v*.xlsx", share="廣達有效份額", ai="AI 伺服器營收", rev="營收",
                   seg=[("AI 伺服器", "AI 伺服器營收", "blk"), ("一般伺服器", "雲端伺服器：一般伺服器", "blk"), ("筆電", "筆電營收", "blk"), ("其他", "其他營收", "blk")]),
    "wiwynn": dict(name="緯穎", why=_why_wiwynn, watch_top="客戶自研晶片伺服器的出貨與份額、毛利率、主要雲端客戶的資本支出指引。", title="緯穎科技", code="6669", glob="wiwynn/dist/*緯穎個股模型_v*.xlsx", share="緯穎有效份額", ai="AI 伺服器營收", rev="營收",
                   share_note="＝校準份額 × 份額相對值（假設）× ASIC 傾斜係數（由上游 ASIC 與 GPU 顆數推得）；份額上升主要來自傾斜係數，模型稱它是最大的單一假設",
                   share_how="緯穎的份額另乘「ASIC 傾斜係數」：ASIC 機櫃占比越高，緯穎的份額越高（模型稱為最大的單一假設）。",
                   seg=[("AI 伺服器", "AI 伺服器營收", "summ"), ("通用伺服器與其他", "通用伺服器與其他", "summ")]),
    "wistron": dict(name="緯創", why=_why_wistron, title="緯創資通", code="3231", glob="wistron/dist/*緯創個股模型_v*.xlsx", share="本體 AI 系統有效份額", ai="本體 AI 系統營收", rev="合併營收", y0=2026,
                    rest="合併營收另含 GPU 基板與運算板、子公司緯穎（併表）與非伺服器事業",
                    limits=["緯穎是併表子公司：合併營收與營業利益全數計入，歸少數股東的部分在表 5 的「少數股權損益」扣除；現金流折現則按緯穎模型算出的每股價值扣掉外部股東的部分（不是按市價）。"],
                    seg=[("本體 AI 系統", "本體 AI 系統", "summ"), ("GPU 基板與運算板", "GPU 基板與運算板", "summ"), ("緯穎（子公司）", "緯穎", "summ"), ("本體其他（一般伺服器、筆電等）", "", "rest")]),
}


def build(key, argv):
    c = CFG[key]
    name = c["name"]
    m = M(name, c["glob"])
    N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
    un, px, tp = m.unit, m.px, m.tp
    gw = m.blk("表1", "B", "部署 GW")
    vpg = m.blk("表1", "B", "每 GW ODM 整櫃價值")
    shr = m.blk("表1", "B", c["share"], nth=1)
    cs = m.blk("表1", "B", "客供比例")
    aiB = m.blk("表1", "B", c["ai"])
    epsB_ = m.summ("表1", "B", "EPS")
    revS = m.summ("表1", "B", c["rev"])
    pe27 = calc("表1", "現價 ÷ 2027 年每股盈餘（基準）", px / epsB_[2], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
    ai_sh = [calc("表1", f"AI 伺服器 ÷ 營收 FY{2026 + i}（基準）", aiB[i] / revS[i + 1], "PL 情境 B 該列 ÷ 營收") for i in range(4)]
    vunit = str(m.raw("PL", f"B{r('PL', '每 GW ODM 整櫃價值', after=r('PL', '情境 B：') if m.has('PL', '情境 B：') else r('PL', '情境 B（'))}") or "")
    ai_nm = "AI 伺服器" if key != "wistron" else "本體 AI 系統"
    props = [["資料中心部署量", f"2026 年 {fmt(gw[0], 1)} → 2027 年 {fmt(gw[1], 1)} → 2028 年 {fmt(gw[2], 1)} GW", "讀自上游 Siliconomics；資料中心層換算值較低（圖 1、圖 7）"],
             ["每 GW 的整櫃組裝價值", f"2026 年 {fmt(vpg[0], 1)} → 2028 年 {fmt(vpg[2], 1)}（{vunit}）", "＝每 GW 的機櫃數 × 每櫃代工價格（模型自建，參考法人說法）；2028 年起相對 2027 年持平是假設"],
             [f"{name}有效份額" if key != "wistron" else "緯創本體 AI 系統有效份額", f"2026 年 {pct(shr[0], 1)} → 2027 年 {pct(shr[1], 1)} → 2028 年 {pct(shr[2], 1)}", c.get("share_note", "2026 年用公司營收與 AI 占比校準（AI 占比含假設）；之後的變動是假設")],
             ["客供比例（客戶自己買零件的部分不認營收）", f"2026 年 {pct(cs[0], 0)} → 2027 年 {pct(cs[1], 0)} → 2028 年 {pct(cs[2], 0)}", "假設；2026 年的客供已含在校準份額內、記為 0，表上是 2027 年起新增的部分"],
             [f"{ai_nm}占營收", f"2026 年 {pct(ai_sh[0], 0)} → 2027 年 {pct(ai_sh[1], 0)} → 2028 年 {pct(ai_sh[2], 0)}", "2026 年的占比是模型輸入（含假設，份額由它反推）；2027 年起由上面幾項算出"],
             ["估值", f"現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍", f"同業比較法按十年歷史倍數乘上 {fmt(m.rm, 2)}（表 3）"]]
    e_g = calc("表1", "基準每股盈餘 2028 ÷ 2026 − 1", epsB_[3] / epsB_[1] - 1, "PL 摘要 EPS FY2028 ÷ FY2026 − 1")
    rest = c.get("rest", "再加上非 AI 事業")
    sec1 = m.sec1(f"模型的命題：{name}的 {ai_nm}營收＝資料中心部署量 × 每 GW 的整櫃組裝價值 × {name}的有效份額 ×（1 − 客供比例），{rest}。會計年度＝日曆年；金額為新台幣。", props,
                  f"核心問題：照市場層的部署量與每 GW 價值往前推，{name}能賺多少、現價反映了多少。<b>基準情境每股盈餘 2026 年 {fmt(epsB_[1], 1)} → 2028 年 {fmt(epsB_[3], 1)} {un}（{spct(e_g, 0)}）</b>；現價是 2027 年的 {fmt(pe27, 1)} 倍。")
    sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev(); sec5 = m.sec_pl(m.eps_take())
    c6 = m.seg(c["seg"], rev=c["rev"], y0=c.get("y0", 2025), how=f"{ai_nm}營收＝部署 GW × 每 GW 整櫃價值 × 有效份額 ×（1 − 客供比例）；非 AI 事業用成長率（假設）。")
    c7 = m.scen3("c7", "圖 7", "「量」：資料中心部署量三個情境差多少？", "部署 GW", "GW", d=1,
                 how=f"部署量讀自上游 Siliconomics（含情境係數）。資料中心層換算的量是 Siliconomics 基準的 {fmt(m.alt_ratio, 2)} 倍（2028 年），換進去後的目標價見圖 1。")
    sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + c7
    shA, shC = m.blk("圖8", "A", c["share"], nth=1), m.blk("圖8", "C", c["share"], nth=1)
    csA, csC = m.blk("圖8", "A", "客供比例"), m.blk("圖8", "C", "客供比例")
    same_sh = max(abs(a - b) for a, b in zip(shA + shC, shr + shr)) < 1e-9
    same_cs = max(abs(a - b) for a, b in zip(csA + csC, cs + cs)) < 1e-9
    sc_txt = ("三個情境的份額與客供比例都相同。" if same_sh and same_cs else
              f"2028 年份額：樂觀 {pct(shA[2], 1)}、基準 {pct(shr[2], 1)}、保守 {pct(shC[2], 1)}；客供比例：樂觀 {pct(csA[2], 0)}、基準 {pct(cs[2], 0)}、保守 {pct(csC[2], 0)}。")
    Y4 = ["2026", "2027", "2028", "2029"]
    c8 = card("c8", "圖 8", f"{name}的份額與客供比例：模型怎麼設？",
              f"基準情境有效份額 2026 年 {pct(shr[0], 1)} → 2028 年 <b>{pct(shr[2], 1)}</b>；客供比例 2026 年 {pct(cs[0], 0)} → 2028 年 <b>{pct(cs[2], 0)}</b>。{sc_txt}",
              line_chart(Y4, [{"name": "有效份額", "y": [v * 100 for v in shr], "color": C[0], "label_pts": [0, 1, 2, 3]}, {"name": "客供比例", "y": [v * 100 for v in cs], "color": C[1], "label_pts": [0, 1, 2, 3]}], "%", ymin=0),
              "有效份額＝公司的 AI 伺服器毛額價值 ÷ 整櫃組裝市場；2026 年用公司營收與 AI 占比校準（AI 占比含假設），之後的變動是假設。客供比例＝客戶自己買零件、公司不認列營收的部分（假設）；2026 年的客供已含在校準份額內、記為 0。" + c.get("share_how", ""), "PL 三情境推導區塊的有效份額列與客供比例列。")
    c9 = m.scen3("c9", "圖 9", f"{ai_nm}營收：三個情境差多少？", c["ai"], m.munit, d=0, how="＝部署 GW × 每 GW 整櫃價值 × 有效份額 ×（1 − 客供比例）。")
    gml = "AI 伺服器毛利率（營收基礎）"
    aigm = m.blk("圖10", "B", gml) if m.has("PL", gml) else None
    c10 = m.scen3("c10", "圖 10", "毛利率往哪裡走？", "合併毛利率" if key == "wistron" else "毛利率", "%", src="summ", cols="CDEFG", scale=100, d=1,
                  how=(f"基準情境 AI 伺服器的毛利率（營收基礎，模型推導值）2026 年 {pct(aigm[0], 1)}、2028 年 {pct(aigm[2], 1)}；客供比例上升時，同樣的毛利除以較小的營收，營收基礎的毛利率會上升。整體毛利率是 AI 伺服器與其他產品的加權。" if aigm else "整體毛利率是各事業毛利率的加權；各事業毛利率是模型假設。"))
    A9, B9, C9 = m.s3["c9"]; A10, B10, C10 = m.s3["c10"]
    c10 = c10.replace("2028 年：", f"基準情境毛利率 2025 年 {pct(B10[0], 1)} → 2027 年 {pct(B10[2], 1)}。2028 年：", 1)
    sec7 = sec("s7", f"7　{name}專屬：份額、AI 伺服器營收與毛利率") + c8 + c9 + c10
    sec8 = m.sec_recon()
    inval = m.std_inval() + [f"<b>營運面</b>：{name}在主要客戶機櫃的份額、客供比例（客戶自購零件）是否上升、AI 伺服器毛利率。", "<b>每季可觀察</b>：月營收、法說的 AI 伺服器比重與毛利率、主要雲端客戶的資本支出指引。"]
    limits = ["公司沒有揭露 AI 伺服器的營收金額與份額；2026 年的 AI 占比含假設，份額由它校準，之後的變動是假設。", "客供比例與 AI 伺服器毛利率是假設；兩者都直接影響營收與獲利。",
              "部署量讀自上游，上游兩層（晶片層、資料中心層）的量還在對帳；每 GW 整櫃價值是模型自建（機櫃數 × 每櫃價格）。"] + c.get("limits", [])
    pend = m.std_pend() + c.get("pend", [])
    sec9 = m.sec_data(inval, pend, limits)
    banner = m.std_banner(name, f"基準每股盈餘 2026 年 {fmt(epsB_[1], 1)} → 2028 年 {fmt(epsB_[3], 1)} {un}。")
    obs = m.std_obs([
        f"<b>{ai_nm}的比重。</b>{ai_nm}占營收 2026 年 {pct(ai_sh[0], 0)} → 2028 年 {pct(ai_sh[2], 0)}；基準每股盈餘 2026 年 {fmt(epsB_[1], 1)} → 2027 年 {fmt(epsB_[2], 1)} → 2028 年 {fmt(epsB_[3], 1)} {un}。",
        f"<b>2027 年起的份額與客供比例是假設。</b>有效份額 2026 年 {pct(shr[0], 1)} → 2028 年 {pct(shr[2], 1)}；客供比例 2026 年 {pct(cs[0], 0)} → 2028 年 {pct(cs[2], 0)}。",
        f"<b>毛利率。</b>2025 年實績 {pct(B10[0], 1)} → 基準情境 2026 年 {pct(B10[1], 1)} → 2027 年 {pct(B10[2], 1)} → 2028 年 {pct(B10[3], 1)}。"])
    if c.get("why"):
        sec1, banner, obs = m.core(sec1, banner, obs, c["why"](m) if callable(c["why"]) else c["why"], c.get("watch_top", "AI 伺服器出貨量與機櫃比重、毛利率、主要雲端客戶的資本支出指引。"), c.get("scen", ""))
    m.finish(f"{c['title']}（{c['code']}）個股閱讀頁", "金額：新台幣", banner, m.std_tiles(), obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, argv[1:])


if __name__ == "__main__":
    build(sys.argv[1], sys.argv)
