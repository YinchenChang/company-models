"""台燿個股閱讀頁 v1.0（從底層資料重做；重點優先、明細收合）。
資料：company-models tuc/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法：python3 tuc.py 輸出.html 清單.json"""
import sys
from hwfam import *

m = M("台燿", "tuc/dist/*台燿個股模型_v*.xlsx")
N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
un, px, tp = m.unit, m.px, m.tp

gwB = m.blk("表1", "B", "部署 GW")
cclB = m.blk("表1", "B", "每 GW 高速 CCL 金額")
shrB = m.blk("表1", "B", "台燿有效份額", nth=1)
prB = m.blk("表1", "B", "台燿年均售價指數")
capB = m.blk("圖9", "B", "平均月產能")
epsB_ = m.summ("表1", "B", "EPS")
pe27 = calc("表1", "現價 ÷ 2027 年每股盈餘（基準）", px / epsB_[2], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
# 營運單項：Sens 上方表（整本重算的加權目標價）取最低的兩個不同驅動
hdr = r("Sens", "驅動", exact=True)
# 敏感度表已由每週換價以現行輸入重算（2026-12-19 起）：結構上無影響的案例應等於現行加權目標價，直接讀
sb = N("圖1", "敏感度表基準核對（2025 年高速材料占比案例，結構上對目標價無影響）", "Sens", "D33")
judge(abs(m.raw("Sens", "D34") - sb) < 1e-6 and abs(sb / m.tp - 1) < 1e-6, f"敏感度頁的基準快照 {sb:.2f} 和現行目標價 {m.tp:.2f} 不同，Sens 要重跑")
m.fcf_q = "現金流折現用的無槓桿自由現金流（不是擴產資金測試）"
m.fcf_note = "模型沒有逐年資本支出排程：資本支出按近三年占營收的比例估，沒有放進新廠擴產的實際投資，所以這張圖不能判斷擴產資金夠不夠（擴產另有可轉債籌資，見模型輸入頁）。"
rows_, j = [], hdr + 2
while isinstance(m.raw("Sens", f"D{j}"), float):
    rows_.append((m.raw("Sens", f"D{j}"), j)); j += 1
n_cases = calc("圖1", "營運單項案例數", float(len(rows_)), f"Sens!D{hdr + 2}:D{j - 1} 的列數")
rows_.sort()
extra, seen = [], set()
short = lambda s: re.sub(r"^台燿 (?:CCL |AI 高速 CCL )?| ÷ 2026$|係數$", "", s).replace("年均售價指數", "售價指數").replace("有效份額", "份額")
clean = lambda a: re.sub(r"（[^）]*）", "", re.sub(r"[：:](低|高)$", "", a)).strip()
for v, jj in rows_:
    nm = clean(m.raw("Sens", f"A{jj}"))
    if nm in seen:
        continue
    seen.add(nm)
    extra.append((f"營運單項：{short(nm)}（{m.raw('Sens', f'B{jj}')}）", N("圖1", f"營運單項：{nm} {m.raw('Sens', f'C{jj}')} 的目標價", "Sens", f"D{jj}")))
    if len(extra) == 2:
        break
# 另一側：會把評等往上推的單項全部列出（每個驅動取一次，由高到低）
ups_, seen_u = [], set()
for v, jj in reversed(rows_):
    nm = clean(m.raw("Sens", f"A{jj}"))
    if U(v) <= U(tp) or rating(U(v)) == m.rate or nm in seen_u:
        continue
    seen_u.add(nm)
    ups_.append((f"{short(nm)}（{m.raw('Sens', f'B{jj}')}）", N("圖1", f"營運單項：{nm} {m.raw('Sens', f'C{jj}')} 的目標價", "Sens", f"D{jj}")))
extra += [(f"營運單項：{a}", v) for a, v in ups_]
m.max_cases = 6 + len(extra)   # 往下、往上會變的都要列，不受 8 列限制
up_rate = rating(U(ups_[0][1])) if ups_ else None
up_txt = "、".join(f"{a}是 {fmt(v, 0)} {un}" for a, v in ups_[:3]) + (f"等 {len(ups_)} 項" if len(ups_) > 3 else "")
import rerun
_pl = calc("重點觀察", "售價指數三年都走低值的加權目標價", rerun.load("tuc", m.tp, judge)["pp_lo"]["tp"], "整本重算：2027–2029 年售價指數 0.97／0.90／0.85")
worst = extra[0][1]
worst_rate = rating(U(worst))
judge(worst_rate != m.rate and up_rate and _pl < worst, f"台燿「單項往下、往上都會換評等」：最低 {worst:.0f}（{worst_rate}）、往上 {len(ups_)} 項、三年低價 {_pl:.0f}")
props = [["部署量（產業每年新增的 AI 電力）", f"2026 年 {fmt(gwB[0], 1)} GW → 2028 年 {fmt(gwB[2], 1)} GW", "讀自上游 Siliconomics；資料中心層的讀數較低（圖 7）"],
         ["每 GW 用的高速銅箔基板金額", f"2026 年 {fmt(cclB[0], 0)} → 2027 年 {fmt(cclB[1], 0)} → 2028 年 {fmt(cclB[2], 0)} 百萬美元", "讀自上游 Siliconomics"],
         ["台燿份額", f"2026 年 {pct(shrB[0], 1)} → 2028 年 {pct(shrB[2], 1)}", "2026 年由高速材料營收反推；之後上升是假設"],
         ["售價指數（2026＝1）", f"2027 年 {fmt(prB[1], 2)} → 2028 年 {fmt(prB[2], 2)} → 2029 年 {fmt(prB[3], 2)}", "假設"],
         ["平均月產能", f"2026 年 {fmt(capB[0], 2)} → 2027 年 {fmt(capB[1], 2)} → 2028 年 {fmt(capB[2], 2)} → 2029 年 {fmt(capB[3], 2)} 百萬張", "新廠開出的時程；產能是營收的上限"],
         ["估值", f"現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍", f"同業比較法按十年歷史倍數乘上 {fmt(m.rm, 2)}（表 3）"]]
sec1 = m.sec1("模型的命題：台燿的高速材料營收＝AI 高速銅箔基板市場（部署 GW × 每 GW 金額）× 台燿份額 × 售價指數，但不能超過月產能能做出來的量。會計年度＝日曆年；金額為新台幣。", props,
              f"核心問題：新產能開出後，份額與單價撐不撐得住。<b>基準情境現價只有 2027 年每股盈餘的 {fmt(pe27, 1)} 倍</b>；{fmt(n_cases, 0)} 個單項案例（含匯率與估值設定）裡目標價最低的約 {fmt(worst, 0)} {un}（{spct(U(worst))}，{worst_rate}），最高的約 {fmt(ups_[0][1] if ups_ else tp, 0)} {un}（{up_rate}）。<b>往下、往上都會換評等。</b>", extra=extra)
sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev(); sec5 = m.sec_pl(m.eps_take())
c6 = m.seg([("高速材料（AI 相關）", "高速材料營收"), ("其他等級", "其他等級營收")], how="高速材料＝AI 高速銅箔基板市場 × 台燿份額 × 售價指數（受產能上限限制）；其他等級用成長率（假設）。高速材料當作 AI 相關的代理，口徑未經公司確認。")
c7 = m.gw_card("c7", "圖 7")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + c7
c8 = m.scen3("c8", "圖 8", "產能夠不夠用？（需求 ÷ 產能上限）", "需求面 ÷ 產能上限", "%", scale=100, d=0, ref=(100, "100%＝產能用滿"),
             how="需求面＝高速材料需求＋其他等級營收；產能上限＝月產能 × 12 × 每張營收 × 組合指數 × 售價指數。超過 100% 表示營收被產能卡住；低於 100% 表示產能有餘。")
A8, B8, C8 = m.s3["c8"]
c8 = c8.replace("2028 年：", f"基準情境 2027 年 {pct(B8[1], 0)} → 2028 年 {pct(B8[2], 0)} → 2029 年 {pct(B8[3], 0)}，<b>產能愈來愈有餘</b>。2028 年：", 1)
c9 = card("c9", "圖 9", "產能開出多快？",
          f"平均月產能 2026 年 {fmt(capB[0], 2)} → 2027 年 {fmt(capB[1], 2)} → 2028 年 {fmt(capB[2], 2)} → 2029 年 {fmt(capB[3], 2)} 百萬張，2029 年是 2026 年的 <b>{fmt(calc('圖9', '月產能 2029 ÷ 2026', capB[3] / capB[0], 'PL 情境 B 平均月產能 FY2029 ÷ FY2026'), 2)} 倍</b>。",
          bar_chart(["2026", "2027", "2028", "2029"], [{"name": "平均月產能", "y": capB}], "百萬張／月"), "新廠（泰國、常熟、中山）開出的時程是模型輸入。", "PL 情境 B 的平均月產能列。")
c10 = m.scen3("c10", "圖 10", "高速材料營收：三個情境差多少？", "高速材料營收", m.munit, src="summ", cols="CDEFG", d=0)
c11 = m.fcf_card("c11", "圖 11")
sec7 = sec("s7", "7　台燿專屬：產能、份額與現金流") + c8 + c9 + c10 + c11
sec8 = m.sec_recon()
inval = m.std_inval() + ["<b>營運面</b>：售價指數與份額。新產能開出後如果需求跟不上（圖 8），價格與稼動率會先反映（推論）。", "<b>每季可觀察</b>：月營收、高速材料占比、毛利率；新廠量產時程。"]
limits = ["高速材料（M7 以上）當作 AI 相關的代理，口徑未經公司確認。", "份額相對值、價格指數、組合指數都是假設。", "年底本益比的分位檢查只有 8 年資料（這項檢查不進目標價）。", "第四季營收用 10、11 月月營收加 12 月假設（與前兩月平均相同），毛利率假設與第三季相同；公司都還沒公布。", "模型沒有另列收支關卡；本頁以現金流折現用的無槓桿自由現金流代替說明（圖 11）。"]
pend = m.std_pend()
sec9 = m.sec_data(inval, pend, limits)
banner = m.std_banner("台燿", f"一次只改一項時最低 {fmt(worst, 0)} {un}（{worst_rate}）、最高 {fmt(ups_[0][1] if ups_ else tp, 0)} {un}（{up_rate}）；售價三年都走低是 {fmt(_pl, 0)} {un}（{rating(U(_pl))}）。")
obs = m.std_obs([
    f"<b>單項假設換掉，往下、往上都會換評等。</b>往下：{extra[0][0].split('：', 1)[1]}是 {fmt(worst, 0)} {un}（{worst_rate}）。往上：{up_txt}（{up_rate}）。",
    f"<b>產能愈來愈有餘。</b>基準情境需求 ÷ 產能上限 2027 年 {pct(B8[1], 0)} → 2028 年 {pct(B8[2], 0)} → 2029 年 {pct(B8[3], 0)}；月產能 2029 年是 2026 年的 {fmt(capB[3] / capB[0], 2)} 倍。",
    f"<b>現價對獲利的倍數低。</b>現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍；同業前瞻本益比中位數 {fmt(m.pe_peer, 1)} 倍（兩者期間不同，粗略對照）。"])
judge(rating(U(_pl)) == "中立" and m.rate == "買進", f"台燿「漲價留不住就降到中立」：{_pl:.0f} 元，現在 {m.rate}")
PP = f"<b>前提是 2026 年的漲價大致留得住</b>：售價三年都走低值時，目標價是 {fmt(_pl, 0)} 元（{spct(U(_pl))}），降到中立；{m.dn_b[0]}的界線是 {fmt(m.dn_b[1], 0)} 元，目標價再少 {pct(1 - m.dn_b[1] / m.tp, 0)} 就會碰到。"
sec1, banner, obs = m.core(sec1, banner, obs, "現價對模型獲利的本益比很低（市場看起來在擔心產能過剩，這是推論）；模型已把產能有餘放進去，獲利仍高。" + PP, "高速材料的售價與稼動率（需求 ÷ 產能）、台燿在新平台的份額、同業擴產進度。", "情境差在部署量、每 GW 金額、份額與售價。")
from simple_cfg2 import R2_REPL
body = sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9
for _x, _y in R2_REPL:
    assert _x in body, _x
    body = body.replace(_x, _y)
m.finish("台燿（6274）個股閱讀頁", "金額：新台幣", banner, m.std_tiles(), obs, body, sys.argv)
