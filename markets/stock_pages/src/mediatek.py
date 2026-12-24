"""聯發科個股閱讀頁 v1.0（從底層資料重做；重點優先、明細收合）。
資料：company-models mediatek/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法：python3 mediatek.py 輸出.html 清單.json"""
import sys
from hwfam import *

m = M("聯發科", "mediatek/dist/*聯發科個股模型_v*.xlsx")
N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
un, px, tp = m.unit, m.px, m.tp

tpu = m.blk("表1", "B", "Google TPU 市場顆數")
shr = m.blk("表1", "B", "聯發科份額：Google TPU")
chips = m.blk("表1", "B", "聯發科顆數：Google TPU")
per = m.blk("表1", "B", "每顆聯發科 ASIC 營收（校準後）")
asicB = m.blk("表1", "B", "AI ASIC 營收（美元）")
j = r("Recon", "FY2028 ASIC（美元）vs 凱基")
kgi = N("表1", "凱基 2028 年 ASIC 營收估計（十億美元）", "Recon", f"B{j}"); kgi_d = N("表1", "模型基準相對凱基（2028 年 ASIC）", "Recon", f"F{j}")
kgi_dA = N("表1", "模型樂觀相對凱基（2028 年 ASIC）", "Recon", f"D{j}")
j = r("Recon", "FY2028：達到凱基 ASIC 所需聯發科顆數"); need = N("圖9", "達到凱基估計所需聯發科顆數（基準每顆營收；百萬顆）", "Recon", f"E{j}")
j = r("Recon", "FY2028：所需顆數 ÷ 市場層 TPU 顆數"); need_sh = N("圖9", "所需顆數 ÷ 市場層 TPU 顆數（基準）", "Recon", f"E{j}")
epsB_ = m.summ("表1", "B", "EPS")
kgi_ch = N("圖9", "凱基假設的 2028 年出貨顆數（百萬顆）", "In", f"E{r('In', 'ss_hu28', exact=True)}")
pe27 = calc("表1", "現價 ÷ 2027 年每股盈餘（基準）", px / epsB_[2], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
x2 = m.tor_abs("圖1", "第二顆 ASIC", "hi", "第二顆 ASIC 單價取高的目標價")
x08 = m.tor_abs("圖1", "第二顆 ASIC", "lo", "第二顆 ASIC 不加價的目標價")
extra = [("營運單項：第二顆 ASIC 單價取高（2028 年 2.5 倍、2029 年 3 倍）", x2), ("營運單項：第二顆 ASIC 不加價", x08)]
props = [["Google TPU 市場顆數", f"2026 年 {fmt(tpu[0], 2)} → 2027 年 {fmt(tpu[1], 2)} → 2028 年 {fmt(tpu[2], 2)} 百萬顆", "讀自上游 Siliconomics；基準情境 2028 年起乘情境係數（假設）"],
         ["聯發科占 TPU 的份額", f"2026 年 {pct(shr[0], 0)} → 2027 年 {pct(shr[1], 0)} → 2028 年 {pct(shr[2], 0)}", "假設。Broadcom 與 Marvell 在本專案口徑合計約八成，聯發科上限約兩成"],
         ["每顆營收（含代購 HBM）", f"2026 年 {fmt(per[0], 1)} → 2028 年 {fmt(per[2], 1)} 千美元", "假設：第二顆 ASIC 使平均核心售價 2028 年為 1.5 倍、2029 年 1.8 倍；公司沒有揭露單價與 HBM 採購方式"],
         ["AI ASIC 營收", f"2026 年 {fmt(asicB[0], 1)} → 2027 年 {fmt(asicB[1], 1)} → 2028 年 {fmt(asicB[2], 1)} 十億美元", f"凱基估 2028 年 {fmt(kgi, 0)} 十億美元，模型基準只有它的 {pct(1 + kgi_d, 0)}"],
         ["估值", f"現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍", f"同業比較法的目標倍數＝同業中位數 × {fmt(m.rm, 2)}（歷史倍數調整；表 3）"]]
sec1 = m.sec1("模型的命題：聯發科的 AI ASIC 營收＝Google TPU 市場顆數 × 聯發科份額 × 每顆營收。會計年度＝日曆年；金額為新台幣（ASIC 另列美元）。", props,
              f"核心問題：照市場層的 TPU 顆數與份額上限往前推，聯發科的 ASIC 營收離賣方估計多遠。<b>基準情境 2028 年是 {fmt(asicB[2], 1)} 十億美元，凱基估 {fmt(kgi, 0)}</b>；差距要靠顆數、份額或單價補。", extra=extra)
sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev(); sec5 = m.sec_pl(m.eps_take())
c6 = m.seg([("AI ASIC", "AI ASIC"), ("手機", "手機"), ("智慧邊緣平台（不含 ASIC）", "智慧邊緣平台"), ("電源 IC", "電源 IC")], how="AI ASIC＝TPU 市場顆數 × 聯發科份額 × 每顆營收（含代購 HBM）× 校準係數 × 匯率；其餘三塊用成長率（假設）。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6
c7 = m.scen3("c7", "圖 7", "「量」：Google TPU 市場顆數三個情境差多少？", "Google TPU 市場顆數", "百萬顆", d=2,
             how=f"顆數讀自上游 Siliconomics（含情境係數）。基準情境 2028 年起顆數打折。資料中心層換算的量是 Siliconomics 基準的 {fmt(m.alt_ratio, 2)} 倍（2028 年），換進去後的目標價見圖 1。")
sec6 = sec6 + c7
c8 = m.scen3("c8", "圖 8", "AI ASIC 營收：三個情境離賣方估計多遠？", "AI ASIC 營收（美元）", "十億美元", d=1, ref=(kgi, f"凱基 2028 年估計 {fmt(kgi, 0)}"),
             take=None, how="凱基的數字是 2028 年單一年度的估計，畫成水平線只供對照。模型的顆數受市場層 TPU 顆數與份額上限限制。")
A8, B8, C8 = m.s3["c8"]
c8 = c8.replace("十億美元。", f"十億美元；凱基估 {fmt(kgi, 0)}，<b>樂觀情境也只有它的 {pct(1 + kgi_dA, 0)}</b>。", 1)
c9 = card("c9", "圖 9", "要做到賣方的數字，需要多少顆？",
          f"以基準情境的每顆營收算，2028 年要出 <b>{fmt(need, 1)} 百萬顆</b>才有 {fmt(kgi, 0)} 十億美元，等於市場層 TPU 顆數的 {pct(need_sh, 0)}；模型給聯發科的份額是 {pct(shr[2], 0)}（{fmt(chips[2], 2)} 百萬顆）。凱基自己假設 {fmt(kgi_ch, 0)} 百萬顆，<b>差距主要在顆數口徑</b>：本專案的份額口徑下聯發科上限約兩成，到不了這個顆數。",
          hbar_chart([("模型：聯發科 2028 年 TPU 顆數", chips[2]), ("達到凱基估計所需顆數（模型單價）", need), ("凱基自己假設的顆數", kgi_ch), ("市場層 2028 年 TPU 顆數", tpu[2])], "百萬顆", colors=[C[0], "#ec4647", "#f47230", "#9aa0a6"], ml=280),
          "所需顆數＝凱基估計的 ASIC 營收 ÷ 模型每顆營收（基準情境）。市場層顆數是基準情境（含情境係數，係數是假設）。凱基的顆數假設是券商說法（有立場），只作對照。", "Recon 所需顆數兩列；PL 情境 B 的 TPU 市場顆數、聯發科顆數。")
c10 = m.scen3("c10", "圖 10", "毛利率：ASIC 變大以後往哪裡走？", "毛利率", "%", src="summ", cols="CDEFG", scale=100, d=1,
              how="模型設定 AI ASIC 含代購 HBM（低毛利的轉售）；核心毛利率、代購 HBM 毛利率與代購比例都是假設。ASIC 占營收比重升高會拉低整體毛利率。")
A10, B10, C10 = m.s3["c10"]
c10 = c10.replace("2028 年：", f"基準情境毛利率 2025 年 {pct(B10[0], 1)} → 2027 年 {pct(B10[2], 1)}。2028 年：", 1)
sec7 = sec("s7", "7　聯發科專屬：ASIC 營收、顆數與毛利率") + c8 + c9 + c10
extra_rows = [m.recon_row("表7", "FY2028 ASIC（美元）vs 凱基", "2028 年 AI ASIC 營收（基準）對 凱基", d=1, unit="十億美元"),
              m.recon_row("表7", "FY2028 EPS vs 凱基", "2028 年每股盈餘（基準）對 凱基"), m.recon_row("表7", "FY2028 EPS vs Citi", "2028 年每股盈餘（基準）對 Citi")]
sec8 = m.sec_recon(extra_rows=extra_rows[:1])
inval = m.std_inval() + ["<b>營運面</b>：第二顆 ASIC 的單價與份額。公司每季法說的 ASIC 營收、客戶數與毛利率是最直接的觀察點。",
                         "<b>上游</b>：市場層的 TPU 顆數與 Broadcom 份額如果修訂，聯發科的份額上限會跟著變。"]
limits = ["公司沒有揭露 ASIC 客戶、每顆單價與 HBM 採購方式；份額與單價是假設。", "份額受本專案 Broadcom 的 TPU 份額口徑限制；賣方路徑與這個口徑不相容，模型沒有自行修改。",
          "十年歷史倍數是手機晶片為主的時期，不含 ASIC 成長的溢價。", "現金流折現的折舊、資本支出、營運資金用 2023–2025 年占營收平均推估，ASIC 比重提高後可能偏離。"]
pend = m.std_pend()
pend.insert(1, f"<b>第二顆 ASIC 的單價。</b>模型基準假設平均核心售價 2028 年為 1.5 倍、2029 年 1.8 倍；賣方說新世代單價是數倍。取高（2.5 倍、3 倍）時加權目標價 {fmt(x2, 0)} {un}（{spct(U(x2))}，{rating(U(x2))}）。若完全不加價是 {fmt(x08, 0)} {un}（{spct(U(x08))}，{rating(U(x08))}）。預設：維持基準，等公司或上游有數字再改。")
sec9 = m.sec_data(inval, pend, limits)
# 評等貼邊的說法依現價決定（2026-12-19）：取較近的一側邊界，列出圖 1b 會跨過它的讀法
_g = [(b[0], abs(b[1] / m.tp - 1)) for b in (m.up_b, m.dn_b) if b]
_nb, _gx = min(_g, key=lambda t: t[1])
_fl = [re.sub(r"^(營運單項|量)：", "", a).replace("（基準、保守下修）", "") for a, v, r_ in m.flips if r_ == _nb]
EDGE = (f"評等貼邊：{'或'.join(_fl[:2])}就變{_nb}；" if _gx < 0.05 and _fl else "")
banner = m.std_banner("聯發科", f"{EDGE}第二顆 ASIC 若不加價是 {fmt(x08, 0)} {un}（{rating(U(x08))}）。")
k19 = m.rr
obs = m.std_obs([
    f"<b>2028 年模型與賣方差在 ASIC。</b>ASIC 營收基準 {fmt(asicB[2], 1)} 十億美元，凱基估 {fmt(kgi, 0)}；2028 年每股盈餘基準 {fmt(epsB_[3], 1)} {un}，凱基 {fmt(k19['2028 年每股盈餘（基準）對 凱基'][0], 1)} {un}。",
    f"<b>差距主要在顆數口徑。</b>凱基假設 {fmt(kgi_ch, 0)} 百萬顆；本專案市場層 2028 年 TPU 顆數 {fmt(tpu[2], 2)} 百萬顆、聯發科份額 {pct(shr[2], 0)}。第二顆 ASIC 單價取高時目標價 {fmt(x2, 0)} {un}（{rating(U(x2))}），不加價時 {fmt(x08, 0)} {un}（{rating(U(x08))}）。",
    f"<b>ASIC 變大，毛利率下降。</b>基準情境毛利率 2025 年 {pct(B10[0], 1)} → 2027 年 {pct(B10[2], 1)}，模型的設定是 ASIC 含低毛利的代購 HBM（毛利率與代購比例都是假設）。"])
sec1, banner, obs = m.core(sec1, banner, obs, "市場看起來照賣方對 ASIC 的預期定價（推論）；模型照 Google TPU 顆數 × 份額算，小很多。", "Google TPU 實際顆數與聯發科拿到的份額、第二顆 ASIC 的單價與時程、ASIC 毛利率。", "情境差在 TPU 顆數、聯發科份額與每顆營收。")
m.finish("聯發科（2454）個股閱讀頁", "金額：新台幣", banner, m.std_tiles(), obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, sys.argv)
