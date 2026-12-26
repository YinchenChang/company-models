"""創意電子個股閱讀頁 v1.0（從底層資料重做；重點優先、明細收合）。
資料：company-models guc/dist 的個股模型活頁簿（計算程式輸出）。不讀任何舊 HTML、html.json、版面程式。
用法：python3 guc.py 輸出.html 清單.json"""
import sys
from hwfam import *

m = M("創意", "guc/dist/*創意個股模型_v*.xlsx")
N, S, r, calc, U = m.N, m.S, m.r, m.calc, m.U
un, px, tp = m.unit, m.px, m.tp

tpu = m.blk("表1", "B", "Google TPU 市場顆數")
ratio = m.blk("表1", "B", "CPU 對 TPU 配比")
own = m.blk("表1", "B", "創意占 Google 自研 CPU")
cpu = m.blk("表1", "B", "創意 CPU 顆數")
epsB_ = m.summ("表1", "B", "EPS")
gmB = m.summ("表1", "B", "毛利率")
pe27 = calc("表1", "現價 ÷ 2027 年每股盈餘（基準）", px / epsB_[2], f"{m.px_cell} ÷ PL 摘要 EPS FY2027")
r_hi = m.tor_abs("圖1", "配比", "hi", "CPU 對 TPU 配比取高值的目標價")
s_lo = m.tor_abs("圖1", "下一代 CPU 創意份額", "lo", "下一代 CPU 創意份額 50% 的目標價")
r_lo = m.tor_abs("圖1", "配比", "lo", "CPU 對 TPU 配比取低值的目標價")
extra = [(a, b) for a, b in [("營運單項：CPU 對 TPU 配比取低值", r_lo), ("營運單項：CPU 對 TPU 配比取高值", r_hi), ("營運單項：下一代 CPU 創意份額 50%", s_lo)] if b is not None]
props = [["Google TPU 市場顆數", f"2026 年 {fmt(tpu[0], 2)} → 2027 年 {fmt(tpu[1], 2)} → 2028 年 {fmt(tpu[2], 2)} 百萬顆", "讀自上游 Siliconomics；基準情境 2028 年起乘情境係數（假設）"],
         ["每顆 TPU 配幾顆自研 CPU", f"2026 年 {fmt(ratio[0], 3)} → 2027 年 {fmt(ratio[1], 2)} → 2028 年 {fmt(ratio[2], 2)}", "假設；法人估的 CPU 顆數隱含更高的配比（模型說明頁）"],
         ["創意占 Google 自研 CPU", f"2026 年 {pct(own[0], 0)} → 2028 年 {pct(own[2], 0)}", "假設；下一代 CPU 是否獨家未定"],
         ["創意 CPU 顆數", f"2026 年 {fmt(cpu[0], 2)} → 2027 年 {fmt(cpu[1], 2)} → 2028 年 {fmt(cpu[2], 2)} 百萬顆", "＝TPU 顆數 × 配比 × 創意占比"],
         ["毛利率", f"2025 年 {pct(gmB[0], 1)} → 2026 年 {pct(gmB[1], 1)} → 2027 年 {pct(gmB[2], 1)}", "量產是晶圓與封裝轉售，量產毛利率是假設；量產比重越高整體毛利率越低"],
         ["估值", f"現價是基準情境 2027 年每股盈餘的 {fmt(pe27, 1)} 倍", f"同業比較法按十年歷史倍數乘上 {fmt(m.rm, 2)}（加成；表 3）"]]
sec1 = m.sec1("模型的命題：創意的營收由委託設計轉為替 Google 量產自研 CPU（晶圓與封裝轉售、毛利率低）；CPU 顆數＝Google TPU 顆數 × 配比 × 創意占比，再加其他 ASIC、車用與委託設計。會計年度＝日曆年；金額為新台幣。", props,
              f"核心問題：照市場層的 TPU 顆數與配比往前推，創意能賺多少、現價需要哪一條路徑。<b>基準情境 2027 年每股盈餘 {fmt(epsB_[2], 1)} {un}，2028 年 {fmt(epsB_[3], 1)} {un}（不再成長）</b>；現價是 2027 年的 {fmt(pe27, 1)} 倍。", extra=extra)
sec2 = m.sec_val(); sec3 = m.sec_sens(); sec4 = m.sec_rev(); sec5 = m.sec_pl(m.eps_take())
c6 = m.seg([("Google CPU 量產", "Google CPU 量產"), ("其他 AI ASIC 量產", "AI ASIC 量產"), ("車用", "車用"), ("其他（委託設計＋其他量產）", "其他（NRE")],
           how="Google CPU 量產＝創意 CPU 顆數 × 每顆營收 × 校準係數 × 匯率；其他 AI ASIC＝市場顆數 × 創意份額 × 每顆營收；車用與其他用成長率（假設）。")
c7 = m.scen3("c7", "圖 7", "「量」：Google TPU 市場顆數三個情境差多少？", "Google TPU 市場顆數", "百萬顆", d=2,
             how=f"顆數讀自上游 Siliconomics（含情境係數）。資料中心層換算的量是 Siliconomics 基準的 {fmt(m.alt_ratio, 2)} 倍（2028 年），換進去後的目標價見圖 1。")
sec6 = sec("s6", "6　驅動因子（含分部營收推導）") + c6 + c7
c8 = m.scen3("c8", "圖 8", "創意的 CPU 顆數：三個情境差多少？", "創意 CPU 顆數", "百萬顆", d=2, how="創意 CPU 顆數＝TPU 市場顆數 × CPU 對 TPU 配比 × 創意占比。三情境的配比與占比不同，2028 年起 TPU 顆數也不同。")
c9 = m.scen3("c9", "圖 9", "毛利率：量產變大以後往哪裡走？", "毛利率", "%", src="summ", cols="CDEFG", scale=100, d=1, how="量產（晶圓與封裝轉售）的毛利率低於委託設計；量產占營收越高，整體毛利率越低。")
A9, B9, C9 = m.s3["c9"]
c9 = c9.replace("2028 年：", f"基準情境毛利率 2025 年 {pct(B9[0], 1)} → 2027 年 {pct(B9[2], 1)}。2028 年：", 1)
c10 = m.scen3("c10", "圖 10", "單一客戶占多少？（Google CPU ÷ 營收）", "Google CPU ÷ 營收", "%", cols="CDEFG", scale=100, d=0, how="Google CPU 量產營收 ÷ 總營收。2025、2026 年的產品別拆分是模型假設，不是公司揭露。比重越高，營收越集中在單一客戶的單一產品。")
A10, B10, C10 = m.s3["c10"]
sec7 = sec("s7", "7　創意專屬：CPU 顆數、毛利率與客戶集中") + c8 + c9 + c10
sec8 = m.sec_recon()
inval = m.std_inval() + ["<b>營運面</b>：CPU 對 TPU 的配比、下一代 CPU 是否仍由創意獨家、每顆單價。", "<b>每季可觀察</b>：公司月營收與法說的量產比重、毛利率；Google 自研 CPU 的導入進度。"]
limits = ["公司沒有揭露客戶名稱與 CPU、AI ASIC、車用的營收金額；2026 年的拆分與毛利率是假設。", "CPU 顆數綁在 TPU 顆數 × 配比；法人估的顆數需要比模型樂觀情境更高的配比（模型說明頁），修訂應由市場層提出。",
          "其他 ASIC 的份額受本專案 Broadcom、Marvell、聯發科份額口徑限制。", "單一客戶集中；保守情境沒有包含失去客戶的情況。"]
pend = m.std_pend()
pend.insert(1, f"<b>歷史倍數加成要不要用。</b>加成 {fmt(m.rm, 2)} 讓同業比較法由 {fmt(m.tp_craw, 0)} 變成 {fmt(m.tp_cadj, 0)} {un}；不用的話加權目標價 {fmt(m.norm, 0)} {un}（{spct(U(m.norm))}），評等是{rating(U(m.norm))}。預設：照模型規則保留。")
sec9 = m.sec_data(inval, pend, limits)
banner = m.std_banner("創意", f"同業比較含歷史倍數加成 {fmt(m.rm, 2)}；不加成，加權目標價是 {fmt(m.norm, 0)} {un}（{rating(U(m.norm))}）。")
obs = m.std_obs([
    f"<b>同業比較靠歷史倍數加成。</b>創意十年來的倍數是同業的 {fmt(m.rm, 2)} 倍，同業比較法因此由 {fmt(m.tp_craw, 0)} 變成 {fmt(m.tp_cadj, 0)} {un}；不加成，加權目標價 {fmt(m.norm, 0)} {un}、{rating(U(m.norm))}。",
    f"<b>2028 年不再成長。</b>基準情境每股盈餘 2027 年 {fmt(epsB_[2], 1)}、2028 年 {fmt(epsB_[3], 1)} {un}；創意 CPU 顆數 2027 年 {fmt(cpu[1], 2)} → 2028 年 {fmt(cpu[2], 2)} 百萬顆。",
    f"<b>營收集中、毛利率走低。</b>Google CPU 占營收 2026 年 {pct(B10[1], 0)} → 2027 年 {pct(B10[2], 0)} → 2028 年 {pct(B10[3], 0)}；毛利率 2025 年 {pct(B9[0], 1)} → 2027 年 {pct(B9[2], 1)} → 2028 年 {pct(B9[3], 1)}。"])
from simple import near_txt   # 評等貼近邊界時補一句（依現價決定）
sec1, banner, obs = m.core(sec1, banner, obs, "營收變大但毛利率走低，2028 年不再成長；就算同業比較用了歷史倍數加成，加權目標價仍低於現價。" + near_txt(m), "Google 自研 CPU 的顆數與創意占比、毛利率是否守住、有沒有第二個量產客戶。", "情境差在 CPU 顆數、創意占比與其他 ASIC。")
m.finish("創意電子（3443）個股閱讀頁", "金額：新台幣", banner, m.std_tiles(), obs, sec1 + sec2 + sec3 + sec4 + sec5 + sec6 + sec7 + sec8 + sec9, sys.argv)
