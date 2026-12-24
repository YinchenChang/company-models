"""Meta 個股閱讀頁 v2.2（2026-12-25；從底層資料重做；重點優先、明細收合）。
版面與計算沿用 hyper.py（雲端大廠：Amazon、Microsoft、Alphabet）的 build，替換清單在 googmeta.py，本檔只放 Meta 的設定、文字與少數用語替換，不改 hyper.py。
Meta 的 AI 算力全部自用，模型沒有「AI 營收」子列；hyper.py 圖 6、表 1 寫「AI 那一塊」的位置改放廣告（公司揭露的營收線），並在文字上註明。
用法（在 company-models 根目錄）：python3 markets/stock_pages/src/meta.py 輸出.html 清單.json；之後 fix_finish.py meta 輸出.html 清單.json"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hyper, googmeta
from googmeta import banner, finish
from bk import K


class MetaK(K):
    """Meta 活頁簿個別列名和 hyper.py 預期的寫法不同：只在找列時換成 Meta 的寫法（數值照讀，不換算）。"""
    ALIAS = {("RevDCF", "EV 需放大為模型的倍數"): "現價所需 EV 為模型的倍數"}

    def r(self, sheet, label, *a, **kw):
        return super().r(sheet, self.ALIAS.get((sheet, label), label), *a, **kw)


hyper.K = MetaK


def recon_meta(k):
    """Recon 合併層：模型基準（D 欄＝情境 B）對共識（F 欄）。"""
    out = []
    for nm, lab, yr in (("2027 年營收", "營收", "FY2027"), ("2027 年每股盈餘（GAAP）", "EPS（GAAP）", "FY2027"), ("2027 年資本支出", "資本支出（本模型含融資租賃本金）", "FY2027"), ("2028 年每股盈餘（GAAP）", "EPS（GAAP）", "FY2028")):
        j = next(i for i in sorted(k.idx["Recon"]) if str(k.idx["Recon"][i].get("A", "")).strip() == lab and k.idx["Recon"][i].get("B") == yr)
        out.append((nm, k.N("表6", f"{nm} 模型基準", "Recon", f"D{j}"), k.N("表6", f"{nm} 共識", "Recon", f"F{j}")))
    return out


def hook(x):
    k, N, r, calc, fmt, pct, spct, U, rating, px = (x[i] for i in "k N r calc fmt pct spct U rating px".split())
    top = x["blocks"]("PL")["B"]
    jd = r("PL", "折舊與攤銷合計", after=top)
    d26, d27, d28 = (N("重點", f"折舊合計 FY{y}（基準）", "PL", f"{c}{jd}") for y, c in ((2026, "G"), (2027, "H"), (2028, "I")))
    ev = N("重點", "現價所需 EV 為模型的倍數", "RevDCF", f"B{r('RevDCF', 'EV 需放大為模型的倍數')}")
    mult = N("重點", "廣告採用倍數（GOOGL 本業）", "Val", f"B{r('Val', 'FoA 與 RL 採用倍數')}")
    med = N("重點", "六家廣告同業中位數", "Val", f"B{r('Val', '數位廣告 NTM EV/EBITDA 中位數')}")
    ncl = N("重點", "尚未起租之租賃義務", "Recon", f"B{next(j for j in sorted(k.idx['Recon']) if '尚未起租之租賃義務' in str(k.idx['Recon'][j].get('A', '')))}")
    dep = N("重點", "目標價中依賴自用 AI 設定的占比", "Val", f"C{r('Val', '讀法 2 依賴合計')}")
    med_tp = x["stp"]("重點", "改用六家中位數", "FoA 倍數改用六家廣告同業中位數")
    jx = r("Sens", "FY2027 資本支出照市場共識")
    g_cons = N("重點", "2027 年資本支出照市場共識時，五年自由現金流扣股利（基準）", "Sens", f"H{jx}")
    cx_cons, cx_mod = N("重點", "2027 年資本支出：市場共識加租賃本金", "In", f"D{r('In', 'cx27_B', exact=True)}"), N("重點", "2027 年資本支出：模型", "In", f"E{r('In', 'cx27_B', exact=True)}")
    g_lo, g_hi = N("重點", "2027 年資本支出成長較慢時的五年現金", "Sens", f"H{r('Sens', 'M6：FY2027 資本支出係數：低')}"), N("重點", "2027 年資本支出成長較快時的五年現金", "Sens", f"H{r('Sens', 'M6：FY2027 資本支出係數：高')}")
    own_tp = x["stp"]("重點", "改用 Meta 自身本業倍數", "FoA 倍數改用 Meta 自身本業倍數")
    s0 = lambda v: fmt(v, 0) if v < 0 else "+" + fmt(v, 0)
    rel = (f"現價約等於基準情境的現金流價值（{fmt(ev, 2)} 倍），倒推不出額外的要求。" if abs(ev - 1) < 0.03 else
           f"現價高於基準情境的現金流價值，要靠更高的利潤率或營收補上。" if ev > 1 else "現價低於基準情境的現金流價值，下面是「可以差到什麼程度」。")
    return dict(g_cons=g_cons, own_tp=own_tp, med_tp=med_tp, s0=s0, d26=d26, d27=d27, d28=d28, ncl=ncl, dep=dep, ev=ev,
        sotp_txt=f"廣告與 Reality Labs 用 Alphabet 扣掉 Anthropic、SpaceX 等持股後的本業倍數 {fmt(mult, 1)} 倍（六家廣告公司中位數是 {fmt(med, 1)} 倍）；Alphabet 模型反過來用 Meta 的本業倍數，兩檔同一規則。自用 AI 只加回新增的營運成本與新買設備的帳面值，沒有另外做現金流折現。",
        eps_txt=f"2028 年起每股盈餘往下，原因是折舊由 2026 年 {fmt(d26, 0)} 增到 2028 年 {fmt(d28, 0)} 十億美元。2026 年含法律費用、遣散與稅務利益等一次性項目。每股金額是 1:1 股票股利之前的口徑。",
        rev4=rel, gate_txt=f"<b>約略打平：正負取決於還沒公布的 2027 年資本支出。</b>模型假設 {fmt(cx_mod, 0)} 十億美元；照市場共識（加租賃本金）的 {fmt(cx_cons, 0)}，基準情境五年合計是 {s0(g_cons)}；成長再慢或再快一些，是 {s0(g_lo)} 或 {s0(g_hi)}。樂觀情境的現金反而較差，因為它假設投資更多。這項檢查只算現金，不含自用 AI 省下或帶來的好處；目標價卻有 {pct(dep, 0)} 靠那份好處，兩者口徑不同。另有 {fmt(ncl, 0)} 十億美元已簽約、還沒起租的租賃，不在這張圖的現金流裡，只進敏感度表。",
        recon_txt=f"資本支出和共識差的一部分是口徑：模型含融資租賃本金，共識不含；同口徑只高約 5%。獲利的差距主要來自折舊（2026 年 {fmt(d26, 0)} → 2028 年 {fmt(d28, 0)} 十億美元）。共識是第三季財報前的數字。",
        pend=[f"<b>廣告倍數。</b>改用六家廣告公司中位數，目標價是 {fmt(med_tp, 0)} 美元（{spct(U(med_tp))}，{rating(U(med_tp))}），評等不變。中位數由兩家小型公司決定，不適合拿來估 Meta，所以改用 Alphabet 的本業倍數；用 Meta 自己的本業倍數是 {fmt(own_tp, 0)} 美元（{rating(U(own_tp))}）。Alphabet 倍數的分母是它財報前的共識獲利，之後若上修，倍數會下降。",
              "<b>2027 年資本支出與費用。</b>公司說 2027 年 1 月底的第四季法說才給數字；模型目前是假設。",
              "<b>共識數字。</b>模型對照的共識是第三季財報前的版本，還沒換成財報後的。"])


def obs(x):
    h = x["hk"]; f, s, u, rt = x["fmt"], x["spct"], x["U"], x["rating"]
    pos = "約等於" if abs(h["ev"] - 1) < 0.03 else "高於" if h["ev"] > 1 else "低於"
    return [
        f"<b>評等：{x['rate']}。</b>加權目標價 {f(x['tp'], 0)} 美元，相對現價 {s(x['up'])}。{x['edge_txt']}",
        f"<b>為什麼中立：</b>現價{pos}基準情境的現金流價值；只看現金流折現 {f(x['tp_dcf'], 0)}（{s(u(x['tp_dcf']))}，{rt(u(x['tp_dcf']))}），只看分部加總 {f(x['tp_sotp'], 0)}（{s(u(x['tp_sotp']))}，{rt(u(x['tp_sotp']))}），兩種方法不一致，各半是中立。差距主要是分部加總不扣資本支出、也不把股權報酬當成本。沒有相對倍數調整這一步。",
        f"<b>「中立」等於假設自用 AI 剛好回本，不是證明它回本。</b>目標價有 {x['pct'](h['dep'], 0)} 靠這個設定；拿掉它是 {f(x['tp_r1'], 0)}（{s(u(x['tp_r1']))}，{rt(u(x['tp_r1']))}）。",
        f"<b>獲利被折舊壓低。</b>基準每股盈餘 2026 年 {f(x['e'][x['YE'].index(2026)], 1)}、2028 年 {f(x['e'][x['YE'].index(2028)], 1)} 美元；折舊 {f(h['d26'], 0)} → {f(h['d28'], 0)} 十億美元。另有 {f(h['ncl'], 0)} 十億美元已簽未起租的租賃沒算進基準。",
        "<b>最需要觀察：</b>廣告曝光數與每則價格的年增、第四季法說給的 2027 年資本支出。<b>1:1 股票股利原訂 2027 年 1 月，因德拉瓦州股東訴訟（預計 4 月 19 日開庭）暫緩；日後除權時股價約減半，目標價與股數要同步調整，不是下跌。</b>"]


CFG = dict(P="Meta", hook=hook, obs=obs, banner=banner, head=lambda x: "五年現金約略打平，正負取決於還沒公布的 2027 年資本支出。", watch="季報的廣告曝光數與每則價格年增、資本支出指引、自由現金流。", glob="meta/dist/*Meta個股模型_v*.xlsx", code="META", title="Meta Platforms（META）", fy=False, eps_lab="EPS（GAAP 稀釋", sens=("D", "E"),
           tpS="情境目標價（A／B／C；DCF 與分部加總加權）", dcfS="DCF 情境價值推到 12 個月後（主值）", sotpS="分部加總每股價值（主值", term="DCF 終值占 EV（A／B／C）", wts=("In", "情境權重 {}", "B", "E"), wacc="WACC（＋wacc_adj",
           r1=("Val", "讀法 1（自用 AI 只計成本）：目標價", "B"), vol=[("量：2028 年新增 AI 容量 ×0.8", "FY2028 新增 MW ÷ FY2027：低"), ("量：2028 年新增 AI 容量 ×1.2", "FY2028 新增 MW ÷ FY2027：高"), ("量：2027–2028 年建置減半（融資受限）", "融資受限：建置延後")],
           seg_sheet="PL", seg=[("廣告", "Advertising"), ("其他營收", "Other revenue"), ("Reality Labs", "Reality Labs")], ai=("廣告", "Advertising"),
           ocf="營運現金流", capex="資本支出合計", recon=recon_meta,
           biz="Meta 的 AI 算力全部自用（廣告推薦、排序與生成式 AI），沒有對外出租；問題是廣告現金流撐不撐得住大幅增加的資本支出，以及自用算力帶來的廣告變現能不能賺回資金成本",
           seg_note="廣告、其他營收（Family of Apps）與 Reality Labs 是公司揭露的營收線；模型沒有 AI 營收子列，AI 的效益反映在廣告的曝光數與每則價格。",
           inval="廣告的曝光數與每則價格年增、資本支出指引（含融資租賃）、自用 AI 帶來的廣告變現能否覆蓋折舊與資金成本、Reality Labs 的虧損。",
           limits=["自用 AI 的價值是設定（效益剛好等於持有成本）；拿掉後評等是放空。設定也不完全中性：資本支出當年就付，效益要等上線才計，所以少建反而目標價較高。",
                   "自用 AI 的在役容量讀 Wattonomics 上線時程，每 MW 持有成本讀 Tokenomics；兩者都是本專案上層模型的推估。",
                   "評價用的利潤率已排除 2026 年的一次性項目；表 5 與圖 5 是財報口徑，沒有排除。",
                   "分部加總加回自用 AI 設備的帳面值，而用來估廣告的 Alphabet 倍數裡，可能已含市場對 Alphabet 自家 AI 設備的評價，兩者可能部分重複。"])

REPL = [("基準情境為負，照本專案的收支關卡規則不列買進（目前評等不是買進，沒有影響）。", "基準情境約略打平、略為負值，正負取決於還沒公布的 2027 年資本支出；照本專案的收支關卡規則，為負時不列買進（目前評等不是買進，沒有影響）。"),
        ("AI 那一塊多大？", "廣告那一塊多大？"),
        ("模型推估（命題子列）；占合併營收", "公司揭露的營收線（模型沒有 AI 營收子列）；占合併營收"),
        ("雲端大廠的「量」是自己的 AI 容量與資本支出；本頁的歸納：關鍵在這些投資能不能賺回資金成本。", "Meta 的「量」是自己的 AI 容量與資本支出；本頁的歸納：關鍵在這些投資能不能由廣告賺回資金成本。")]

if __name__ == "__main__":
    googmeta.build(CFG, ["meta.py", "gm", sys.argv[1], sys.argv[2]])
    finish(sys.argv[1], REPL)
