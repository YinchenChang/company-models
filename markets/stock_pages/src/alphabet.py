"""Alphabet 個股閱讀頁 v2.2（2026-12-25；從底層資料重做）。版面與計算沿用 hyper.py，替換清單在 googmeta.py，本檔只放 Alphabet 的設定與文字。
用法（在 company-models 根目錄）：python3 markets/stock_pages/src/alphabet.py 輸出.html 清單.json；之後 fix_finish.py alphabet 輸出.html 清單.json"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hyper, googmeta
from googmeta import banner, finish


def hook(x):
    k, N, r, calc, fmt, pct, spct, U, rating = (x[i] for i in "k N r calc fmt pct spct U rating".split())
    In = lambda nm, key, col="E", fig="重點": N(fig, nm, "In", f"{col}{r('In', key, exact=True)}")
    sh, px = In("Google 持有 Anthropic 股數（十億股）", "ant_sh"), In("Anthropic 股價", "ant_px")
    own = In("本系列 Anthropic 模型目標價", "ant_px", "D")
    mv = calc("重點", "Anthropic 持股市值", sh * px, "股數 × 股價")
    hc = In("上市持股折價", "hold_hc")
    mvn = calc("重點", "Anthropic 持股計入價值（扣折價）", mv * (1 - hc), "市值 ×（1 − 折價）")
    rpo = N("重點", "已簽約、24 個月內至少可認列的雲端營收", "Recon", f"B{r('Recon', 'Google Cloud 剩餘履約義務')}")
    jc = r("Recon", "本模型 Google Cloud 營收 2026Q4–2028Q3")
    cl, clx = N("重點", "模型同期雲端營收", "Recon", f"B{jc}"), N("重點", "模型同期雲端營收 ÷ 已簽約可認列", "Recon", f"C{jc}")
    j0 = r("Sens", "上市持股（Anthropic、SpaceX）折價：低")
    tp_full = N("重點", "持股完全不打折的加權目標價", "Sens", f"D{j0}")
    shares = calc("重點", "Alphabet 約當股數（十億股）", In("流通股數", "sh_out") + In("轉換股數", "conv_sh"), "流通股＋轉換股")
    j = r("Val", "加權目標價／上檔空間／投資建議（Anthropic 用本系列目標價）")
    tp_own = N("重點", "Anthropic 改用本系列目標價時的加權目標價", "Val", f"B{j}")
    jd = r("PL", "折舊合計", after=x["blocks"]("PL")["B"])
    d26, d27, d28 = (N("重點", f"折舊合計 FY{y}（基準）", "PL", f"{c}{jd}") for y, c in ((2026, "G"), (2027, "H"), (2028, "I")))
    je = r("PL", "EPS（不含權益證券損益", after=x["blocks"]("PL")["B"])
    e26 = N("重點", "2026 年每股盈餘（不含權益證券損益）", "PL", f"G{je}")
    e27 = N("重點", "2027 年每股盈餘（不含權益證券損益）", "PL", f"H{je}")
    mult = N("重點", "搜尋與 YouTube 採用倍數（META 本業）", "Val", f"B{r('Val', 'Search、YouTube、Alphabet 層級採用倍數')}")
    med = N("重點", "六家廣告同業中位數", "Val", f"B{r('Val', '數位廣告（Search、YouTube、Network')}")
    ns = dict(px=px, own=own, mv=mv, mvn=mvn, mvps=calc("重點", "Anthropic 持股每股價值（扣折價）", mvn / shares, "計入價值 ÷ 約當股數"), tp_own=tp_own, d26=d26, d27=d27, d28=d28, e26=e26, e27=e27)
    return dict(ns,
        sotp_txt=f"搜尋與 YouTube 用 Meta 扣掉其他投資後的本業倍數 {fmt(mult, 1)} 倍（六家廣告公司中位數是 {fmt(med, 1)} 倍，只用在聯播網）；Meta 模型反過來用 Alphabet 的本業倍數，兩檔同一規則。雲端的 AI 用自身的現金流折現。Anthropic 與 SpaceX 持股用市價打八折，大約只夠付處分稅。",
        eps_txt=f"2026 年含持股評價利益；扣掉它是 {fmt(e26, 2)} 美元，2027 年 {fmt(e27, 2)} 美元。營收在長、每股盈餘卻往下，原因是折舊由 {fmt(d26, 0)} 增到 {fmt(d27, 0)} 十億美元。",
        rev4="", gate_txt="",
        recon_txt=f"獲利比共識低，主因是模型的折舊增加得快（2026 年 {fmt(d26, 0)} → 2027 年 {fmt(d27, 0)} → 2028 年 {fmt(d28, 0)} 十億美元）。共識是第三季財報前的數字。",
        pend=[f"<b>Anthropic 持股。</b>模型用市價 {fmt(px, 2)} 美元打八折；完全不打折是 {fmt(tp_full, 0)} 美元（{rating(U(tp_full))}）。本系列對 Anthropic 自己的目標價是 {fmt(own, 2)} 美元，比市價低；改用它，Alphabet 目標價是 {fmt(tp_own, 0)} 美元（{spct(U(tp_own))}，{rating(U(tp_own))}），評等不變。預設：用市價打八折。",
              f"<b>雲端其他的成長起點。</b>第三季實績比模型用的近四季平均高，沒有拿來當起點，原因有二：那一季含 Wiz 併入與 TPU 出貨；而且已簽約的雲端合約，24 個月內至少可認列 {fmt(rpo, 0)} 十億美元，模型同期的雲端營收已是它的 {fmt(clx, 1)} 倍，再往上要靠還沒簽的合約。若採用，目標價會高一些，評等不變（數字見模型 README）。",
              "<b>共識數字。</b>模型對照的共識是第三季財報前的版本，還沒換成財報後的。"])


def obs(x):
    h = x["hk"]; f, s, u, rt = x["fmt"], x["spct"], x["U"], x["rating"]
    i26, i28 = x["i26"], x["i28"]
    return [
        f"<b>評等：{x['rate']}。</b>加權目標價 {f(x['tp'], 0)} 美元，相對現價 {s(x['up'])}。{x['edge_txt']}",
        f"<b>為什麼中立：兩種方法一低一高，平均後落在中間。</b>只看現金流折現 {f(x['tp_dcf'], 0)}（{s(u(x['tp_dcf']))}，{rt(u(x['tp_dcf']))}），只看分部加總 {f(x['tp_sotp'], 0)}（{s(u(x['tp_sotp']))}，{rt(u(x['tp_sotp']))}）。現金流折現把龐大的資本支出全額扣掉，同業倍數不扣。沒有相對倍數調整這一步。",
        f"<b>評等的支點是自用 AI。</b>模型設定自己用掉的 AI 算力剛好賺回成本，沒有公司數據佐證；拿掉這份價值，目標價是 {f(x['tp_r1'], 0)}（{s(u(x['tp_r1']))}，{rt(u(x['tp_r1']))}）。搜尋三個情境（{f(x['tpS'][0], 0)}／{f(x['tpS'][1], 0)}／{f(x['tpS'][2], 0)}）反而都是中立。",
        f"<b>營收在長，獲利被折舊吃掉。</b>基準營收兩年 {s(x['g_rev'], 0)}；扣掉持股評價利益的每股盈餘 2026 年 {f(h['e26'], 1)}、2028 年 {f(x['e'][x['YE'].index(2028)], 1)} 美元；折舊 {f(h['d26'], 0)} → {f(h['d28'], 0)} 十億美元。",
        f"<b>最需要觀察：</b>自用 AI 帶來的搜尋與訂閱營收、雲端利益率、資本支出。Anthropic 持股計入 {f(h['mvn'], 0)} 十億美元（市價打八折，每股約 {f(h['mvps'], 0)} 美元），它也是 Google Cloud 的大客戶，兩邊會一起漲跌。"]


CFG = dict(hyper.CFG["googl"], hook=hook, obs=obs, banner=banner, head=lambda x: f"五年自由現金流扣股利 {x['fmt'](x['gate'][1], 0)} {hyper.MU}。",
           sens=("D", "E"),
           watch="季報的搜尋營收年增、雲端營收與利益率、折舊、資本支出指引、自由現金流。",
           inval="搜尋營收與每次查詢的變現、Google Cloud 的 AI 營收、自用 AI 有沒有帶來可辨認的營收、資本支出指引與股權發行、Anthropic 股價與付款能力。",
           seg_note="雲端的 AI、TPU 系統銷售、雲端其他是模型的拆法，不是公司揭露的分部；雲端其他裡面也含 AI 服務與 Wiz，兩者不能當成 AI 與非 AI 的分界，看 Google Cloud 合計比較可靠。",
           limits=["雲端的 AI 營收與 AI 容量是模型推估，公司沒有這樣揭露。", "自用 AI 的價值是設定（剛好等於成本），也可能和搜尋成長已含的 AI 好處重複；拿掉後評等是放空。", "Anthropic 與 SpaceX 持股用市價打八折，大約只夠付處分稅；鎖定期與大額賣出的壓價沒有另外打折。", "分部加總加回自用 AI 設備的帳面值，而搜尋用的 Meta 倍數裡，可能已含市場對 Meta 自家 AI 設備的評價，兩者可能部分重複。",
                   "TPU 對外銷售每年 13 十億美元是財報前的賣方估計，公司沒有揭露金額，可能偏低。"])
REPL = [("雲端大廠的「量」是自己的 AI 容量與資本支出；本頁的歸納：關鍵在這些投資能不能賺回資金成本。", "關鍵在這些投資能不能賺回資金成本；自用的那七成，模型設定剛好賺回成本。")]

if __name__ == "__main__":
    googmeta.build(CFG, ["alphabet.py", "gm", sys.argv[1], sys.argv[2]])
    finish(sys.argv[1], REPL)
