"""Celestica 個股閱讀頁（從底層資料重做；重點優先、明細收合）。
資料：company-models celestica/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法（在 company-models 根目錄或任一 worktree）：python3 markets/stock_pages/src/celestica.py 輸出.html 清單.json"""
import sys, os
import stocklib
stocklib.REPO = os.environ.get("REPO") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
from hwfam import *

m = M("Celestica", "celestica/dist/*Celestica個股模型_v*.xlsx", unit="美元", munit="十億美元")
m.summ_ng = True                 # 每股盈餘圖用公司調整後 EPS（與共識、同業倍數同口徑）
N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
un, px, tp = m.unit, m.px, m.tp
m.conv_note = " 年的 AI IT 資本支出與 ASIC 系統市場用延伸期年增假設（Siliconomics 只到 2029 年），其餘照模型同一套推導。"

SEGS = [("AI 交換器", "AI 交換器營收"), ("Networking 其他", "Networking 其他"), ("AI 客製 ASIC 運算平台", "AI 客製 ASIC 運算平台營收"), ("儲存", "儲存"), ("ATS", "ATS")]
_t = r("PL", "情境 B：")
YY = ["2026", "2027", "2028", "2029"]
cy = m.row("表1", "AI IT 資本支出（情境 B）", "PL", r("PL", "AI IT 資本支出", after=_t), "DEFG", YY)
swm = m.row("表1", "AI 交換器市場（情境 B）", "PL", r("PL", "AI 交換器市場", after=_t), "DEFG", YY)
asm = m.row("表1", "ASIC 系統市場（情境 B）", "PL", r("PL", "ASIC 系統市場", after=_t), "DEFG", YY)
swk = m.row("表1", "交換器份額 ÷ 2026（情境 B）", "PL", r("PL", "Celestica 交換器份額 ÷ 2026 年", after=_t), "EFG", YY[1:])
cpk = m.row("表1", "ASIC 系統份額 ÷ 2026（情境 B）", "PL", r("PL", "Celestica ASIC 系統份額 ÷ 2026 年", after=_t), "EFG", YY[1:])
j = r("PL", "Celestica 占 AI 交換器市場（2026 校準）"); shsw = N("表1", "Celestica 占 AI 交換器市場（2026 校準）", "PL", f"E{j}")
j = r("PL", "Celestica 占 ASIC 系統市場（2026 校準）"); shas = N("表1", "Celestica 占 ASIC 系統市場（2026 校準）", "PL", f"E{j}")
aiB = m.blk("圖7", "B", "AI 營收合計"); aiA = m.blk("圖7", "A", "AI 營收合計"); aiC = m.blk("圖7", "C", "AI 營收合計")
revB = m.summ("圖8", "B", "營收", cols="DEFG")
ai_sh26 = calc("表1", "AI 占營收 2026E", aiB[0] / revB[0], "AI 營收合計 ÷ 營收（2026E）")
cons_tp = N("圖1", "市場共識目標價（平均）", "Val", f"B{r('Val', '市場共識目標價')}")
_ds = r("Val", "0.1 DCF")
tvshB = N("圖1", "終值現值占 EV（情境 B）", "Val", f"C{r('Val', '其中：終值現值占 EV', after=_ds)}")
wacc_ = N("圖1", "WACC", "Val", f"B{r('Val', 'WACC', exact=True, after=_ds)}")
j = r("Recon", "FY2027 EPS vs 共識"); cons27 = N("表1", "共識 2027 調整後 EPS", "Recon", f"B{j}"); eps27 = N("表1", "模型 2027 調整後 EPS（基準）", "Recon", f"E{j}")
j = r("Recon", "FY2027 營收 vs 公司指引"); co27 = N("表1", "公司 2027 營收指引", "Recon", f"B{j}"); rev27 = N("表1", "模型 2027 營收（基準）", "Recon", f"E{j}")
j = r("Recon", "FY2028 營收 ÷ FY2027"); g28 = [N("圖8", f"FY2028 營收 ÷ FY2027（情境 {s}）", "Recon", f"{c}{j}") for s, c in zip("ABC", "BCD")]
pe_own = N("表1", "本公司前瞻 P/E（未來 12 個月共識）", "Val", f"B{r('Val', '本公司前瞻 P/E')}")
iw = N("表1", "現價隱含的 WACC", "RevDCF", f"B{r('RevDCF', '現價隱含的 WACC')}")
def sens_case(prefix, fig, label):
    jj = next(i for i in sorted(m.idx["Sens"]) if str(m.idx["Sens"][i].get("B", "")).startswith(prefix))
    return N(fig, label, "Sens", f"C{jj}")
tp_own = sens_case("同業比較法：改用本公司現價前瞻", "圖1", "同業法改用本公司現價倍數的加權目標價")
tp_uc = sens_case("2028、2029 年產業量三個情境都不打折", "圖1", "三個情境的產業量都不打折的加權目標價")
tp_v01 = sens_case("2028、2029 年產業量三個情境都用基準係數", "圖1", "樂觀情境也打折（v0.1 口徑）的加權目標價")
tp_5p = sens_case("同業比較法：不加智邦", "圖1", "同業不加智邦的加權目標價")
ucB = [N("表1", f"基準情境顆數係數 {y} 年", "In", f"E{r('In', k, exact=True)}") for y, k in ((2028, "um28_B"), (2029, "um29_B"))]
ucC = N("表1", "保守情境顆數係數 2028 年", "In", f"E{r('In', 'um28_C', exact=True)}")
ucC29 = N("表1", "保守情境顆數係數 2029 年", "In", f"E{r('In', 'um29_C', exact=True)}")
tp_alt3 = sens_case("三個情境（含樂觀）的產業量都乘另一側讀數", "圖1", "三個情境的產業量都乘另一側讀數比值的加權目標價（只供對照）")
tp_flat = sens_case("2028 年起份額不再增加", "圖1", "2028 年起份額不再增加的加權目標價")
tp_ems = sens_case("同業比較法：只用美股 EMS", "圖1", "同業只用 Flex、Jabil 的加權目標價")
tp_nn = sens_case("ASIC 系統市場改用非 NVIDIA 平台的顆數係數", "圖1", "ASIC 系統市場改用非 NVIDIA 平台係數的加權目標價")
nnB = [N("表1", f"非 NVIDIA 平台顆數係數 {y} 年", "In", f"E{r('In', k, exact=True)}") for y, k in ((2028, "asic_uc28"), (2029, "asic_uc29"))]
tp_ab = sens_case("樂觀情境的份額與利益率改用基準值", "圖1", "樂觀情境的份額與利益率改用基準值的加權目標價")
tp_lo = sens_case("ASIC 系統與交換器份額（三情境、各年） 全取 in.csv 低值／高值（低）", "圖1", "份額全取低值的加權目標價")
cons_x = calc("圖1", "分析師平均目標價 ÷ 2027 年共識 EPS", cons_tp / cons27, "Val 市場共識目標價 ÷ Recon 共識 2027 調整後 EPS")
peer_x = calc("圖1", "同業中位數 × 相對倍數調整", m.pe_peer * m.rm, "Val 同業前瞻 P/E 中位數 × 相對倍數調整係數")
props = [["AI 的量（兩個市場）", f"AI 交換器市場 2026 {fmt(swm[0], 0)} → 2027 {fmt(swm[1], 0)} → 2028 {fmt(swm[2], 0)}；ASIC 系統市場 {fmt(asm[0], 0)} → {fmt(asm[1], 0)} → {fmt(asm[2], 0)} 十億美元", f"讀 Siliconomics 與網通模型。三個情境 2026、2027 年相同；2028 年起樂觀用原始顆數（不打折），基準乘 {fmt(ucB[0], 3)}（2029 年 {fmt(ucB[1], 3)}）、保守乘 {fmt(ucC, 3)}（2029 年 {fmt(ucC29, 3)}）。同一批 TPU 與客製晶片，也試過較高的自研晶片係數 {fmt(nnB[0], 2)}（2029 年 {fmt(nnB[1], 3)}），見重點觀察"],
         ["AI 營收的起點", f"2026 年 AI 約占營收 {pct(ai_sh26, 0)}：Networking 的 85%、Compute & Storage 的 80%", "假設。公司只揭露 Networking、Compute & Storage 與 HPS（設計參與）金額，沒有拆 AI；下限錨點：HPS 前三季約 59 億美元、約占 Networking 71%（10-Q）"],
         ["2026 年份額", f"占 AI 交換器市場 {pct(shsw, 1)}、占 ASIC 系統市場 {pct(shas, 1)}", "由上兩列反推（校準），不是第三方份額"],
         ["2027 年份額變化", f"交換器 ×{fmt(swk[0], 2)}、ASIC 系統 ×{fmt(cpk[0], 2)}：使 2027 年營收 {fmt(rev27, 1)}，約等於公司指引 {fmt(co27, 1)}", "假設（接受指引）。依據：OpenAI 推論系統、AMD Helios 交換器、1.6T 十案，公司說 2027 年下半年明顯高於上半年"],
         ["2028 年以後份額", f"交換器 ×{fmt(swk[1], 2)}、ASIC 系統 ×{fmt(cpk[1], 2)}（2029 年起持平）", "假設。2027 年新案的全年效果；沒有實證"],
         ["利益率", "CCS 分部利益率 2027 9.25%、2029 起 9.0%；ATS 6.7%", "2027 年由公司指引 9.0% 反推；之後守在指引附近是假設"],
         ["估值", f"現價是未來 12 個月共識每股盈餘的 {fmt(pe_own, 1)} 倍；同業中位數 {fmt(m.pe_peer, 1)} 倍", f"反向現金流折現：現價要折現率 {pct(iw, 1)} 才成立（模型 {pct(wacc_, 1)}）"]]
sec1 = m.sec1("模型的命題：營收＝AI 交換器＋Networking 其他＋AI 客製 ASIC 運算平台＋儲存＋ATS；兩塊 AI＝上游市場（讀自 Siliconomics 與網通模型）× Celestica 份額。曆年制；金額為美元。", props,
              f"對上投資主軸：算力硬體多屬「靠出貨量」的段落，方向表偏空；代工毛利薄、前三大客戶占營收約三分之二。Celestica 的差異是設計參與（白牌交換器與客製 ASIC 平台由它設計 [Interested-party]），不是純組裝。"
              f"<b>模型接受公司 2027 年指引；分歧在 2028 年：Siliconomics 基準的 ASIC 系統市場 2028 年比 2027 年少 {pct(1 - asm[2] / asm[1], 0)}，基準營收只成長 {spct(g28[1] - 1, 0)}</b>，公司則說 2028 年客戶需求預測明顯高於 2027 年 [Interested-party]。")
sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev()
sec5 = m.sec_pl(m.eps_take(), gaap="US GAAP", basis="美國一般公認會計原則（GAAP）稀釋 EPS；圖上的每股盈餘是公司調整後口徑（排除股票薪酬、總報酬交換公允價值、攤銷與重組，與共識同口徑）。2026 年含前三季實績與第四季指引，2027 年起為預估。")
c6 = m.seg(SEGS, src="blk", y0=2026, how="AI 兩塊＝上游市場 × 份額（份額變化是假設）；Networking 其他、儲存、ATS 用成長率（假設）。2026 年三塊是公司投資人日說的全年金額，AI 占比是假設。")
sec6 = sec("s6", "6　驅動因子（含五塊營收推導）") + c6
c7 = m.scen3("c7", "圖 7", "AI 營收：三個情境差多少？", "AI 營收合計", "十億美元", src="blk", cols="DEFG", d=1,
             how="AI 營收＝AI 交換器市場（AI IT 資本支出 × 交換器強度）× 交換器份額 ＋ ASIC 系統市場（TPU 與其他 ASIC 顆數 × 每顆 IT 資本支出 × 基準顆數係數）× ASIC 系統份額。三個情境差在兩處：2028 年起的產業量（樂觀不打折、基準與保守打折）與份額路徑。2026 年是錨點年（三情境相同）。")
rows8 = [["市場：AI 交換器"] + [fmt(v, 1) for v in swm], ["市場：ASIC 系統"] + [fmt(v, 1) for v in asm], ["營收：AI 合計（基準）"] + [fmt(v, 1) for v in aiB], ["營收：合計（基準）"] + [fmt(v, 1) for v in revB]]
c8 = card("c8", "圖 8", "上游的量在 2028 年停下來，營收跟著停嗎？",
          f"Siliconomics 基準下，ASIC 系統市場 2027 → 2028 年由 {fmt(asm[1], 0)} 降到 {fmt(asm[2], 0)} 十億美元，AI 交換器市場由 {fmt(swm[1], 0)} 到 {fmt(swm[2], 0)}。模型讓份額在 2028 年再升（假設），<b>基準營收 2028 年仍只是 2027 年的 {fmt(g28[1], 2)} 倍</b>（樂觀 {fmt(g28[0], 2)}、保守 {fmt(g28[2], 2)}）。",
          bar_chart(YY, [{"name": "ASIC 系統市場", "y": asm}, {"name": "AI 交換器市場", "y": swm}], "十億美元") + fold(table(["十億美元"] + YY, rows8), "展開市場與營收表"),
          "市場取自模型 PL 情境 B 推導區塊（讀 Siliconomics 與網通模型）；倍數取自 Recon。", "PL 情境 B 推導區塊；Recon FY2028 營收 ÷ FY2027 列。")
c9 = m.scen3("c9", "圖 9", "客製 ASIC 運算平台營收往哪裡走？", "AI 客製 ASIC 運算平台營收", "十億美元", src="blk", cols="DEFG", d=1,
             how=f"運算平台營收＝ASIC 系統市場 × Celestica 份額（2026 年校準 {pct(shas, 1)}）。樂觀：新案順利、份額續升；保守：2027 年指引落空一成、之後客戶把量分給第二家代工。")
sec7 = sec("s7", "7　Celestica 專屬：上游的量與份額") + c8 + c7 + c9
extra_rows = [m.recon_row("表6", "FY2027 營收 vs 公司指引", "2027 年營收（基準）對 公司指引", d=1, unit="十億美元"),
              m.recon_row("表6", "FY2026 營收 vs 公司指引", "2026 年營收（模型）對 公司指引", d=1, unit="十億美元")]
sec8 = m.sec_recon(extra_rows=extra_rows)
inval = m.std_inval() + ["<b>營運面</b>：每季 Networking 與 Compute & Storage 營收、HPS 金額、前三大客戶占比，以及 2027 年第一季財報是否維持 400 億美元指引，是最直接的觀察點。",
                         "<b>上游</b>：Siliconomics 的 ASIC 顆數（含 2028、2029 年的基準顆數係數）或 AI IT 資本支出修訂，AI 營收會等比例變動。"]
limits = ["AI 與非 AI 的拆分、2027 年以後的份額路徑都沒有公司揭露，是模型最大的假設。", "AI 交換器強度讀網通模型，其交換器市場含 NVIDIA 交換晶片；Celestica 的份額是對這個總量的比例，不是可比的市占率。",
          "同業前瞻本益比＝收盤 ÷ 未來 12 個月共識每股盈餘。Flex、Jabil、緯穎是財報後的數字；鴻海、廣達是 10-12 的共識，早於第三季財報，查不到更新的。", "智邦的共識是 10-14 的，早於 11 月的第三季財報，也早於出口管制名單事件；股價已因單一事件大跌，倍數偏低。它現在不是決定中位數的兩家，影響是零，但再跌就會拉低中位數。", "產業 β 取 US 伺服器／EMS 組（含本公司）。",
          "2027 年營運資金占用以公司說法反推（營運資金增加約為營收增加的 8%），與實際可能差很多。"]
pend = m.std_pend()
pend.insert(0, f"<b>2028 年的量讀 Siliconomics 還是公司。</b>公司說 2028 年客戶需求預測明顯高於 2027 年；Siliconomics 基準把 2028 年產業量乘 {fmt(ucB[0], 3)}（樂觀情境不乘）。三個情境都不打折時加權目標價 {fmt(tp_uc, 2)} {un}（{spct(U(tp_uc))}，{rating(U(tp_uc))}）。預設：維持 Siliconomics 基準，交上游層級判斷。")
pend.insert(1, f"<b>另一側讀數要不要連樂觀情境一起縮放。</b>照兩讀數固定規格，另一側讀數只縮放基準與保守情境的產業量；樂觀情境用原始顆數、不縮放；若樂觀情境也縮放為 {fmt(tp_alt3, 2)} {un}（{spct(U(tp_alt3))}，{rating(U(tp_alt3))}）。預設：照固定規格，交方法線判斷。")
pend.insert(2, f"<b>同業名單。</b>只用美股 EMS（Flex、Jabil）時 {fmt(tp_ems, 2)} {un}（{spct(U(tp_ems))}，{rating(U(tp_ems))}）；台灣代工倍數較低。加入智邦（同樣做設計參與的交換器廠）之前的 5 家是 {fmt(tp_5p, 2)} {un}。預設：維持原 5 家加智邦共 6 家（依業務重疊選定，不看結果挑）。")
pend.insert(3, f"<b>同一批客製晶片該用哪個顆數係數。</b>本檔的 ASIC 系統市場用各平台共用的 {fmt(ucB[0], 3)}（2029 年 {fmt(ucB[1], 3)}）；Broadcom 等檔用較高的自研晶片係數。照前一版的自研晶片係數 {fmt(nnB[0], 2)}（{fmt(nnB[1], 3)}）改基準與保守情境，目標價 {fmt(tp_nn, 2)} {un}（{spct(U(tp_nn))}，{rating(U(tp_nn))}）；現行的自研晶片係數已調低，結果會落在兩者之間（推論）。預設：基準不改，並列。")
sec9 = m.sec_data(inval, pend, limits, upstream="Siliconomics（AI IT 資本支出、TPU 與其他 ASIC 顆數、基準顆數係數）與 AI 網通模型（交換器強度）；版本見模型輸入頁出處欄")
banner = m.std_banner("Celestica", f"2028 年產業量三個情境都不打折是 {fmt(tp_uc, 0)} {un}（{rating(U(tp_uc))}）；同業只比美股兩家是 {fmt(tp_ems, 0)}（{spct(U(tp_ems))}，{rating(U(tp_ems))}），貼近買進線。")
obs = m.std_obs([
    f"<b>2027 年照指引，2028 年是分歧點。</b>基準 AI 營收 2026 {fmt(aiB[0], 1)} → 2027 {fmt(aiB[1], 1)} → 2028 {fmt(aiB[2], 1)} 十億美元；樂觀 2028 {fmt(aiA[2], 1)}、保守 {fmt(aiC[2], 1)}。客製晶片的量也試過較高的係數：由 {fmt(ucB[0], 2)} 改成 {fmt(nnB[0], 2)}，是 {fmt(tp_nn, 0)} {un}（{spct(U(tp_nn))}，{rating(U(tp_nn))}）。",
    f"<b>為什麼模型 {fmt(tp, 0)} 美元遠低於分析師平均目標價 {fmt(cons_tp, 0)}（stockanalysis 2026-12-10）？</b>主因是倍數：分析師平均目標價約是 2027 年共識每股盈餘的 {fmt(cons_x, 1)} 倍；模型的同業法只用 {fmt(peer_x, 1)} 倍（6 家同業中位數 {fmt(m.pe_peer, 1)} 倍 × 相對倍數調整 {fmt(m.rm, 3)}），現金流折現用折現率 {pct(wacc_, 1)}。",
    f"<b>模型與共識在 2027 年接近。</b>2027 年調整後每股盈餘基準 {fmt(eps27, 2)} {un}，共識約 {fmt(cons27, 2)}。"])
sec1, banner, obs = m.core(sec1, banner, obs, f"市場用未來 12 個月每股盈餘約 {fmt(pe_own, 0)} 倍定價，接近代工同業；模型接受 2027 年的公司指引；2028 年起，樂觀情境照原始顆數繼續成長，基準與保守情境的產業量打折，份額再升 [Assumed] 也只撐住營收。兩種估值都在現價附近，所以是中立。樂觀情境要產業量不打折、份額再升、利益率再升三件事同時成立；後兩項改回基準值是 {fmt(tp_ab, 0)} {un}（{spct(U(tp_ab))}）。",
                           "2027 年第一季財報是否維持 400 億美元指引、2028 年客戶需求的具體數字、Siliconomics 2028–2029 年 ASIC 顆數修訂。", "情境差在 2028 年起的產業量、份額路徑與 CCS 利益率。")
m.finish("Celestica（CLS）個股閱讀頁", "金額：美元；曆年制", banner, m.std_tiles(), obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, sys.argv)
