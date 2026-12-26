"""Amphenol 個股閱讀頁 v2.1（從底層資料重做；重點優先、明細收合）。
資料：company-models amphenol/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法（在 company-models 根目錄或任一 worktree）：python3 markets/stock_pages/src/amphenol.py 輸出.html 清單.json"""
import sys, os
import stocklib
stocklib.REPO = os.environ.get("REPO") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
from hwfam import *

m = M("Amphenol", "amphenol/dist/*Amphenol個股模型_v*.xlsx", unit="美元", munit="十億美元")
m.summ_ng = True                 # 每股盈餘圖用公司調整後 EPS（與共識、同業倍數同口徑）
N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
un, px, tp = m.unit, m.px, m.tp
m.noadj_why = "不在專案的十年前瞻倍數資料檔內"
m.noadj_why2 = "本公司不在專案的十年前瞻倍數資料檔內"
m.conv_note = " 年的 AI IT 資本支出用延伸期年增假設（Siliconomics 只到 2029 年），其餘照模型同一套推導。"

AI_L = "AI（IT datacom 中 AI 相關）"
SEGS = [("AI 相關", AI_L), ("非 AI IT datacom", "非 AI IT datacom"), ("國防", "國防"), ("商用航太", "商用航太"), ("工業", "工業"), ("汽車", "汽車"), ("行動裝置", "行動裝置"), ("通訊網路", "通訊網路")]
sv = {nm: m.summ("圖8", "B", lab, cols="DEFG") for nm, lab in SEGS}
sv["已簽約併購"] = [calc("圖8", f"已簽約併購 FY{2026 + i}（基準）", v, "PL 摘要 已簽約併購列（2026 年無）") for i, v in enumerate([0.0] + m.summ("圖8", "B", "已簽約併購", cols="EFG"))]
dlt = {nm: calc("圖8", f"{nm} 營收變動 2026→2029（基準）", v[3] - v[0], f"PL 摘要 {nm} 2029 − 2026") for nm, v in sv.items()}
ai_d = dlt["AI 相關"]
non_d = calc("圖8", "非 AI 合計變動 2026→2029（基準）", sum(v for k, v in dlt.items() if k != "AI 相關"), "非 AI 各列相加")
dl28 = {nm: calc("圖8", f"{nm} 營收變動 2028→2029（基準）", v[3] - v[2], f"PL 摘要 {nm} 2029 − 2028") for nm, v in sv.items()}
ai_dd = dl28["AI 相關"]; non_dd = calc("圖8", "非 AI 合計變動 2028→2029（基準）", sum(v for k, v in dl28.items() if k != "AI 相關"), "非 AI 各列相加")
aiA = m.summ("圖7", "A", AI_L, cols="DEFG"); aiB = sv["AI 相關"]; aiC = m.summ("圖7", "C", AI_L, cols="DEFG")
_t = r("PL", "情境 B：")
cy = m.row("表1", "AI IT 資本支出（情境 B）", "PL", r("PL", "AI IT 資本支出", after=_t), "DEFG", ["2026", "2027", "2028", "2029"])
cu = m.row("表1", "AI 銅高速互連營收（情境 B）", "PL", r("PL", "AI 銅高速互連營收", after=_t), "DEFG", ["2026", "2027", "2028", "2029"])
cush = m.row("表1", "銅份額 ÷ 2026（情境 B）", "PL", r("PL", "Amphenol 銅份額", after=_t), "EFG", ["2027", "2028", "2029"])
_tc = r("PL", "情境 C：")
cuC = m.row("表1", "銅份額 ÷ 2026（情境 C）", "PL", r("PL", "Amphenol 銅份額", after=_tc), "EFG", ["2027", "2028", "2029"])
cpC = m.row("表1", "銅轉光額外折減（情境 C）", "PL", r("PL", "銅轉光額外折減", after=_tc), "EFG", ["2027", "2028", "2029"])
cpo = m.row("表1", "銅轉光額外折減（情境 B）", "PL", r("PL", "銅轉光額外折減", after=_t), "EFG", ["2027", "2028", "2029"])
j = r("PL", "Amphenol 占 AI 銅互連市場"); shcu = N("表1", "Amphenol 占 AI 銅互連市場（2026 校準）", "PL", f"E{j}")
j = r("PL", "CommScope CCS 2026 營收"); ccs = N("表1", "CommScope CCS 2026 營收", "PL", f"E{j}")
j = r("PL", "AI 營收 2026E"); ai26 = N("表1", "AI 營收 2026E", "PL", f"E{j}")
rev26 = calc("表1", "營收 2026E（基準）", sum(v[0] for v in sv.values()), "PL 情境 B 摘要各終端市場 2026 年相加")
nonai_sh = calc("表1", "非 AI 營收占比 2026E", 1 - ai26 / rev26, "1 − AI 營收 2026E ÷ 營收 2026E")
cons_tp = N("圖1", "市場共識目標價（平均）", "Val", f"B{r('Val', '市場共識目標價')}")
_ds = r("Val", "0.1 DCF")
tvshB = N("圖1", "終值現值占 EV（情境 B）", "Val", f"C{r('Val', '其中：終值現值占 EV', after=_ds)}")
ronic_ = N("圖1", "永續期 RONIC", "Val", f"B{r('Val', '永續期 RONIC', after=_ds)}")
wacc_ = N("圖1", "WACC", "Val", f"B{r('Val', 'WACC', exact=True, after=_ds)}")
j = r("Recon", "FY2027 EPS vs 共識"); cons27 = N("表1", "共識 2027 調整後 EPS", "Recon", f"B{j}"); eps27 = N("表1", "模型 2027 調整後 EPS（基準）", "Recon", f"E{j}")
pe_own = N("表1", "本公司前瞻 P/E（共識）", "Val", f"B{r('Val', '本公司前瞻 P/E')}")
iw = N("表1", "現價隱含的 WACC", "RevDCF", f"B{r('RevDCF', '現價隱含的 WACC')}")
def sens_case(prefix, fig, label):
    jj = next(i for i in sorted(m.idx["Sens"]) if str(m.idx["Sens"][i].get("B", "")).startswith(prefix))
    return N(fig, label, "Sens", f"C{jj}")
tp_own = sens_case("同業比較法：改用本公司現價前瞻", "圖1", "同業法改用本公司現價倍數的加權目標價")
tp_flat = sens_case("AI IT 資本支出 2027 年起持平", "圖1", "AI IT 資本支出 2027 年起持平的加權目標價")
tp_altw = sens_case("產業部署 GW 改用另一側讀數", "圖1", "產業部署改讀 Wattonomics 換算值的加權目標價")
tp_nocr = sens_case("同業比較法：同業不含 Credo", "圖1", "同業不含 Credo 的加權目標價")
tp_c28 = sens_case("FY2028 營收照共識", "圖1", "2028 年營收照共識的加權目標價")
tp_te = sens_case("同業比較法：只用美股連接器與光纖", "圖1", "同業只用 TE、Corning 的加權目標價")
tp_aiup = next(N("圖1", "AI 營收 ×1.2 的加權目標價", "Sens", f"C{i}") for i in sorted(m.idx["Sens"]) if str(m.idx["Sens"][i].get("B", "")).startswith("AI 營收（2027–2032）") and U(m.idx["Sens"][i]["C"]) > m.up)
m.why_noalt = (f"本模型不另做兩讀數並列的目標價；量改讀 Wattonomics 換算值（AI 營收乘讀數比）列為敏感度一案："
               f"加權目標價 {fmt(tp_altw, 2)} {un}（相對模型 {spct(tp_altw / tp - 1)}，{rating(U(tp_altw))}）")
props = [["AI 營收的量", f"AI IT 資本支出 2026 {fmt(cy[0], 0)} → 2028 {fmt(cy[2], 0)} → 2029 {fmt(cy[3], 0)} 十億美元", "讀 Siliconomics v0.26 基準；2029 年比 2028 年少，AI 營收跟著降"],
         ["AI 營收的起點", f"2026 年約 {fmt(ai26, 1)} 十億美元（IT datacom 的七成）", "公司說第三季 AI 約占 IT datacom 四分之三；全年七成是假設"],
         ["銅高速互連的份額", f"2026 年校準為 AI 銅互連市場的 {pct(shcu, 1)}；基準 2027 ×{fmt(cush[0], 2)}、2029 起 ×{fmt(cush[2], 2)}", f"假設。公開資料沒有份額數字；保守情境 2027 ×{fmt(cuC[0], 2)}、2029 起 ×{fmt(cuC[2], 2)}：新機櫃平台增加的部分，三分之一被別家拿走"],
         ["銅轉光", f"網通模型已含 2029 年 scale-up 光學兩成，基準不再另外折減；保守情境 2028 ×{fmt(cpC[1], 2)}、2029 ×{fmt(cpC[2], 2)}，等於轉光比網通模型早一年", "假設。公司第三季法說：互連需求增加同時帶動銅與光；沒有公開證據顯示轉光比網通模型快"],
         ["非 AI 終端市場", "國防、航太、工業、汽車、行動裝置、通訊網路各自成長率；2027 年加已簽約併購", f"假設。CommScope CCS（2026 年約 {fmt(ccs, 1)} 十億美元）已併入通訊網路、IT datacom 與工業"],
         ["估值", f"現價是共識前瞻本益比 {fmt(pe_own, 1)} 倍；同業中位數 {fmt(m.pe_peer, 1)} 倍", f"反向現金流折現：現價要折現率 {pct(iw, 1)} 才成立"]]
sec1 = m.sec1("模型的命題：營收＝AI（銅高速互連＋電源、光纖等其他 AI 內容）＋七個非 AI 終端市場＋已簽約併購；AI＝AI IT 資本支出（讀自 Siliconomics）× 內容比。曆年制；金額為美元。", props,
              f"對上投資主軸：網通與互連屬「靠出貨量」的硬體段，方向表為偏空；但 Amphenol 2026 年約 {pct(nonai_sh, 0)} 營收是非 AI 分部（國防、航太、工業、汽車、行動裝置、通訊網路與非 AI IT datacom），不是純 AI 出貨股。"
              f"核心問題：AI 機櫃銅互連在 CPO 普及前的量與份額，以及 AI 出貨放慢時非 AI 撐不撐得住。<b>基準情境 2027 年 AI 營收由第三季訂單支持；2028→2029 年 AI 營收{'增加' if ai_dd >= 0 else '減少'} {fmt(abs(ai_dd), 1)}，非 AI 增加 {fmt(non_dd, 1)} 十億美元</b>；非 AI 撐得住營收，但撐不起現在的本益比。")
sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev()
sec5 = m.sec_pl(m.eps_take(), gaap="US GAAP", basis="美國一般公認會計原則（GAAP）稀釋 EPS；圖上的每股盈餘是公司調整後口徑（只排除併購費用與一次性稅務，與共識同口徑）。2026 年含前三季實績與第四季指引，2027 年起為預估。")
c6 = m.seg(SEGS + [("已簽約併購", "已簽約併購", "rest")], y0=2026, how="AI＝AI IT 資本支出 × 內容比（假設）；非 AI 各市場用成長率（假設）。2026 年的終端市場是公司全年成長說法換算，AI 占 IT datacom 七成是假設。")
sec6 = sec("s6", "6　驅動因子（含終端市場營收推導）") + c6
c7 = m.scen3("c7", "圖 7", "AI 營收：三個情境差多少？", AI_L, "十億美元", src="summ", cols="DEFG", d=1,
             how="AI 營收＝AI IT 資本支出（Siliconomics 部署 GW × 每 GW IT 資本支出）×〔銅互連強度（網通模型）× 轉光折減 × 銅份額 ＋ 其他 AI 內容比〕。三個情境的 AI IT 資本支出相同，差在銅份額、轉光速度與其他 AI 內容。2026 年是錨點年（三情境相同）。")
rows8 = [[nm, fmt(sv[nm][0], 1), fmt(sv[nm][2], 1), fmt(sv[nm][3], 1), ("+" if dlt[nm] >= 0 else "−") + fmt(abs(dlt[nm]), 1)] for nm in sv]
c8 = card("c8", "圖 8", "AI 放慢時，非 AI 撐得住嗎？（2026→2029，基準）",
          f"2026→2029 年 AI {'增加' if ai_d >= 0 else '減少'} {fmt(abs(ai_d), 1)}、非 AI 增加 <b>{fmt(non_d, 1)}</b> 十億美元。<b>但 2028→2029 年 AI {'增加' if ai_dd >= 0 else '減少'} {fmt(abs(ai_dd), 1)}，非 AI 只增加 {fmt(non_dd, 1)}</b>：非 AI 能把營收撐在高點附近，撐不出成長。",
          bar_chart(list(sv), [{"name": "2026→2029 營收變動", "y": [dlt[nm] for nm in sv]}], "十億美元") + fold(table(["十億美元", "2026", "2028", "2029", "2026→2029"], rows8), "展開終端市場營收表"),
          "各塊營收取自模型 PL 情境 B 摘要；2026 年終端市場是公司全年成長說法換算（合計＝前三季實績＋第四季指引）。", "PL 情境 B 摘要的終端市場列。")
c9 = m.scen3("c9", "圖 9", "銅高速互連營收往哪裡走？", "AI 銅高速互連營收", "十億美元", src="blk", cols="DEFG", d=1,
             how=f"銅營收＝AI IT 資本支出 × 銅互連強度（網通模型，2029 年已含 scale-up 光學兩成）× 轉光折減 × Amphenol 銅份額（2026 年校準 {pct(shcu, 1)}）。樂觀情境份額與強度維持；基準假設 2028 年起份額略降；保守假設新機櫃平台增加的部分被別家拿走三分之一、轉光比網通模型早一年。")
sec7 = sec("s7", "7　Amphenol 專屬：AI 與非 AI、銅互連") + c8 + c7 + c9
extra_rows = [m.recon_row("表6", "FY2027 營收 vs 共識", "2027 年營收（基準）對 共識", d=1, unit="十億美元"),
              m.recon_row("表6", "FY2026 營收 vs 公司指引", "2026 年營收（模型）對 公司指引中點", d=1, unit="十億美元")]
sec8 = m.sec_recon(extra_rows=extra_rows)
inval = m.std_inval() + ["<b>營運面</b>：每季法說的 IT datacom 營收與 AI 占比、訂單出貨比，是最直接的觀察點。",
                         "<b>上游</b>：Siliconomics 的部署 GW 或每 GW IT 資本支出修訂，AI 營收會等比例變動；網通模型的銅互連強度（scale-up 轉光的時點）修訂，銅營收跟著變。"]
limits = ["AI 營收中銅與其他內容的拆分、銅份額與轉光折減都沒有公司揭露，是模型最大的假設。", "2026 年各終端市場是用公司全年成長說法換算，不是公司揭露的金額。",
          "第三季訂單 122 億美元沒有拆產品，也沒有說交貨時點；基準假設年化後 95% 在 2027 年認列。", "同業共識日期不一：TE 是 11 月 27 日、Corning 是 11 月 30 日、嘉澤是 12 月 4 日、Credo 是 12 月 15 日，都在最近一季財報之後。",
          "2026 年 11 月 24 日公司公告：無擔保循環信用額度由 30 億擴大到 50 億美元、2031 年 11 月到期，用於一般營運，沒有動用；不影響估值。",
          "β 用本公司自己的 5 年 β（1.28）去槓桿後再調整；前版借用光通訊公司的 β，折現率偏高。"]
pend = m.std_pend()
pend.insert(0, f"<b>同業名單是否保留 Credo。</b>Credo 的前瞻本益比是四家最低，四家中位數 {fmt(m.pe_peer, 1)} 倍因此偏低。不含 Credo 時加權目標價 {fmt(tp_nocr, 2)} {un}（{spct(U(tp_nocr))}，{rating(U(tp_nocr))}）。預設：維持現行名單（看結果前定好）。")
pend.insert(1, f"<b>2028 年以後的 AI 資本支出。</b>這是模型與共識的主要差距。2028 年營收若照共識，加權目標價是 {fmt(tp_c28, 2)} {un}（{spct(U(tp_c28))}，{rating(U(tp_c28))}）。預設：照 Siliconomics，等上游更新。")
sec9 = m.sec_data(inval, pend, limits, upstream="Siliconomics v0.26（部署 GW、每 GW IT 資本支出）與 AI 網通模型 v0.2.3（銅互連強度）")
r_dcf, r_cmp = rating(U(m.tp_dcf)), rating(U(m.tp_cadj))
banner = (f"<p>Amphenol 現價 {fmt(px, 2)} 美元（{m.px_date}），加權目標價 <b>{fmt(tp, 2)} 美元（{spct(m.up)}）</b>，{m.rate}。"
          f"<b>2028 年營收怎麼看，會翻轉評等：</b>照市場共識，目標價是 {fmt(tp_c28, 2)}（{spct(U(tp_c28))}），{'剛好' if abs(tp_c28 / m.up_b[1] - 1) < .01 else ''}{'變成' if rating(U(tp_c28)) != m.rate else '仍是'}{rating(U(tp_c28))}。中立線是 {fmt(m.up_b[1], 2)}，比模型目標價高 {pct(m.up_b[1] / tp - 1, 0)}。</p>"
          f"<p>現金流折現 {fmt(m.tp_dcf, 2)}（{r_dcf}），同業比較 {fmt(m.tp_cadj, 2)}（{r_cmp}）。</p>")
obs = m.std_obs([
    f"<b>兩種估值方法{'一致' if r_dcf == r_cmp else '不一致'}。</b>只看現金流折現是{r_dcf}（{spct(U(m.tp_dcf))}），只看同業比較是{r_cmp}（{spct(U(m.tp_cadj))}）；本公司不做相對倍數調整，所以沒有第三個讀法。各占一半後是{m.rate}。",
    f"<b>什麼會讓評等變成中立？</b>中立線是 {fmt(0.75 * px, 2)} {un}。2028 年營收照共識是 {fmt(tp_c28, 2)}，{rating(U(tp_c28))}；AI 營收 2027 年起多兩成是 {fmt(tp_aiup, 2)}，{'仍是放空、只差一點' if tp_aiup < 0.75 * px else '也會變中立'}；同業只用 TE 與 Corning 是 {fmt(tp_te, 2)}，{'仍是放空、只差一點' if tp_te < 0.75 * px else '也會變中立'}。模型 {fmt(tp, 0)} {un}低於分析師目標價最低值 85（平均 {fmt(cons_tp, 2)}，stockanalysis 2026-12-01）。"])
sec1, banner, obs = m.core(sec1, banner, obs, f"2027 年模型比共識{'高' if eps27 > cons27 else '低'} {pct(abs(eps27 / cons27 - 1), 0)}（每股盈餘 {fmt(eps27, 2)} 對 {fmt(cons27, 2)} {un}），差在 2028 年以後。市場用約 {fmt(pe_own, 0)} 倍本益比，等於假設 AI 成長延續；模型照 Siliconomics 的部署量，AI 資本支出 2028 年只小增（{fmt(cy[1], 0)} → {fmt(cy[2], 0)} 十億美元）、2029 年 {fmt(cy[3], 0)}。",
                           "每季訂單與訂單出貨比、IT datacom 的 AI 占比，以及 Siliconomics 2028–2029 年部署量修訂。", "情境差在銅份額、轉光速度、其他 AI 內容與非 AI 成長。")
m.peer_src = lambda: ""   # 同業說明在下面自己換
m.finish("Amphenol（APH）個股閱讀頁", "金額：美元；曆年制；每股已按 2026-09 一拆二調整", banner, m.std_tiles(), obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, sys.argv)
p = sys.argv[1]; t = open(p, encoding="utf-8").read()
_p = [plain(x) for x in m.std_pend()]
for a_, b_ in (("（倍數是用較早的前瞻每股盈餘按股價變動換算，假設共識每股盈餘不變）", "（倍數＝這一天的收盤 ÷ 未來 12 個月共識每股盈餘；共識是 11 月底到 12 月中的資料）"),
               ("（用較早的前瞻每股盈餘按股價變動換算）", "（收盤；共識每股盈餘是 11 月底到 12 月中的資料）"),
               (_p[-2], f"<b>同業比較法的期間。</b>目標時點是股價日加 12 個月，用那之後 12 個月的每股盈餘（{fmt(m.eps_ntm, 2)} 美元），乘上同業現在的倍數；等於假設同業倍數一年後不變。全庫個股同一口徑。"),
               (_p[-1], f"<b>共識的日期。</b>市場共識目標價是 {m.cons_date} 的，不是現價日的資料；只作對照，不進目標價。")):
    assert t.count(a_) == 1, a_
    t = t.replace(a_, b_)
_old5 = "模型把日曆年 2027 年以後標為「對帳中」（上游兩層的量還沒對齊）。"
_old5b = "模型把 2027 年以後標為「對帳中」（上游兩層的量還沒對齊）。"
for o_ in (_old5, _old5b):
    t = t.replace(o_, "AI 營收讀 Siliconomics 基準部署量（Coord 頁）；Wattonomics 換算值不做並列目標價，只列為敏感度一案（加權目標價 " + fmt(tp_altw, 2) + " " + un + "，" + spct(tp_altw / tp - 1) + "）。")
assert "對帳中" not in t
_c1 = "同業比較是同業倍數（含歷史相對倍數調整）乘上本公司的前瞻獲利或淨值"
assert t.count(_c1) == 1
t = t.replace(_c1, "同業比較是同業前瞻本益比中位數乘上本公司 12 個月後的前瞻調整後每股盈餘（本公司不在專案的十年前瞻倍數資料檔內，不做歷史相對倍數調整）")
open(p, "w", encoding="utf-8").write(t)      # 版本字樣與「這次改了什麼」由 fix_finish.py 寫入
