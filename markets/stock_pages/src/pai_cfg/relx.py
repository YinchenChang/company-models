# RELX 閱讀頁 v2.1 設定：文字裡的模型數字一律由程式從成品活頁簿讀出並登錄來源格（ledger/relx.json）；公司公告數字標明出處。
def _r(K, sh, prefix, nth=0):
    """列號：In 頁用鍵名，其餘頁用 A 欄開頭文字"""
    return K.s.find(sh, prefix, nth)


def _n(K, fig, sh, prefix, col, label, nth=0):
    """讀成品儲存格並登錄來源格（ledger）"""
    return K.s.N(fig, label, sh, f"{col}{_r(K, sh, prefix, nth)}")


def _p(v, d=0, sign=False):
    t = f"{v * 100:.{d}f}%"
    return (t.replace("-", "−") if v < 0 else ("+" + t if sign else t))


def _st(K, fig, key, side, label):
    """Sens 一列的加權目標價（key＝鍵欄、side＝方向欄）"""
    s = K.s
    same = lambda v: str(v) == side or (isinstance(v, (int, float)) and side.replace(".", "").isdigit() and abs(v - float(side)) < 1e-9)
    r = next(i for i in sorted(s.idx["Sens"]) if s.idx["Sens"][i].get("F") == key and same(s.idx["Sens"][i].get("C")))
    return s.N(fig, label, "Sens", f"D{r}")


def _tr(K, tp):
    """目標價（對最新收盤的上檔空間、評等）"""
    return f"{K.F(tp)} {K.V['un']}（{_p(K.U(tp), 0, True)}，{K.rating(K.U(tp))}）"




def _flip(K, fig, bound, cm, w=0.5):
    """相對倍數單獨變動時，評等跨過界線（bound＝上檔空間）的值：同業法對相對倍數是線性，本頁計算"""
    cp = _n(K, fig, "Val", "Comparable 目標價", "B", "Comparable 目標價")
    return cm + (K.px2 * (1 + bound) - K.tp) / (w * cp / cm)


def _thesis(K):
    T = "命題"
    inc = _n(K, T, "Seg", "AI 淨效果之二：GenAI 加價營收增量", "K", "情境 B FY2032 GenAI 加價營收增量", 1) / 1000
    ero = _n(K, T, "Seg", "AI 淨效果之一：替代侵蝕", "K", "情境 B FY2032 替代侵蝕", 1) / 1000
    inf = _n(K, T, "Seg", "AI 淨效果之三：推論成本", "K", "情境 B FY2032 推論成本", 1) / 1000
    rev = _n(K, T, "Seg", "合併營收", "K", "情境 B FY2032 合併營收", 1) / 1000
    net = _n(K, T, "Seg", "AI 淨效果（增量 − 侵蝕 − 推論成本）", "K", "情境 B FY2032 AI 淨效果", 1) / 1000
    cm = _n(K, T, "In", "cm_adj", "E", "相對倍數 rel_mult")
    now = _n(K, T, "Val", "本公司現行 P／S ÷ 同業中位數", "B", "本公司現行 P／S ÷ 同業中位數")
    hi = _n(K, T, "In", "cm_adj", "F", "相對倍數近五年最高")
    ps = _n(K, T, "In", "ps_peer", "E", "同業中位 P／S")
    mi = _n(K, T, "RevDCF", "現價隱含的 FY2032 營業利益率", "B", "現價隱含 FY2032 營業利益率")
    m32 = _n(K, T, "RevDCF", "情境 B FY2032 營業利益率", "B", "情境 B FY2032 營業利益率")
    ron = _st(K, T, "ronic_sp", "ROIC", "RONIC 改用公司投入資本報酬率 15.4% 的加權目標價（Sens）")
    return (f"RELX 靠專有的風險資料、期刊與法律內容收訂閱費，近一年基礎營收成長約 7%。AI 對它的影響是分歧的：GenAI 產品可以加價，通用模型也可能取代部分客戶。模型算出來兩邊大致相抵，情境 B 的 FY2032 AI 淨效果為 {net:.2f} 十億英鎊".replace("-", "−")
            + f"（加價 {inc:.2f}、替代 {ero:.2f}、推論成本 {inf:.2f}），約占當年營收的 {abs(net) / rev * 100:.0f}%，所以 AI 不是目標價低於現價的原因。<br>"
            f"目標價低於現價，原因在估值。同業中位 P/S 為 {ps:.2f} 倍，RELX 過去五年的相對倍數中位只有 {cm:.2f}、最高 {hi:.2f}，現在{'是 ' + format(now, ".2f") + '，比過去五年任何一點都高' if now > hi else '是 ' + format(now, ".2f")}。模型假設它回到歷史中位，也就是市場給的估值會往下修；現價則假設目前的相對位置能維持。"
            f"現金流折現也偏低，因為終值採新投資報酬率等於資金成本的保守算法；若改用公司揭露的投入資本報酬率 15.4%，加權目標價為 {_tr(K, ron)}。在這個算法下，現價要成立，FY2032 營業利益率須為 {_p(mi, 1)}，情境 B 為 {_p(m32, 1)}，這個差距同樣取決於終值算法，不代表市場預期利益率會升到那裡。<br>"
            "合計後目標價 {tp} 美元、上檔 {up}，評等{rate}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法同向低於現價。").format(**K.V)


def _rate_note(K):
    cm = _n(K, "投資建議", "In", "cm_adj", "E", "相對倍數 rel_mult")
    lo = _n(K, "投資建議", "In", "cm_adj", "D", "相對倍數近五年最低"); hi = _n(K, "投資建議", "In", "cm_adj", "F", "相對倍數近五年最高")
    tlo = _st(K, "投資建議", "cm_adj", "低", "相對倍數取近五年最低的加權目標價（Sens）"); thi = _st(K, "投資建議", "cm_adj", "高", "相對倍數取近五年最高的加權目標價（Sens）")
    now = _n(K, "投資建議", "Val", "本公司現行 P／S ÷ 同業中位數", "B", "本公司現行 P／S ÷ 同業中位數")
    return (f"撐住中立的是相對倍數 {cm:.2f}，由歷史股價算出，不是公司數字；以最新收盤計，低於約 {_flip(K, '投資建議', -0.25, cm):.2f} 就轉為放空，現行值是 {now:.2f}。過去五年的區間是 {lo:.2f} 到 {hi:.2f}：取最低值目標價為 {_tr(K, tlo)}，取最高值為 {_tr(K, thi)}。"
            + "現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法同向；樂觀 {upA}、保守 {upC}。{nsens} 項敏感度有 {nfl} 項改變評等。".format(**K.V))


def _why(K):
    f = "理由"
    r27 = _n(K, f, "Seg", "合併營收", "F", "情境 B FY2027E 營收", 1)
    return (f"營運穩健，評等由估值決定。情境 B 的 FY2027E 營收 {r27:,.0f} 百萬英鎊，增幅有一部分來自匯率：約六成營收以美元計價，"
            "英鎊由上半年平均 1.35 美元貶到約 1.28 美元，換算後的營收變大，美元債也同時變大。")


def _risk(K):
    f = "風險"
    one = _st(K, f, "cm_adj", "1.00", "相對倍數取 1.00 的加權目標價（Sens）")
    tri = _st(K, f, "ps_peer", "只用 TRI、WKL、FDS", "同業只用 TRI、WKL、FDS 的加權目標價（Sens）")
    bt = _st(K, f, "beta_raw", "高", "β 取 0.9 的加權目標價（Sens）")
    return (f"往上：相對倍數取 1.00，目標價 {_tr(K, one)}。往下：同業只留性質較近的 TRI、WKL、FactSet 為 {_tr(K, tri)}；"
            f"β 由偏低的 0.27 改為 0.9 為 {_tr(K, bt)}。")


C = dict(
    dir="software_ai",
    name='RELX',
    title='RELX',
    code='RELX',
    tk='RELX',
    un='美元',
    eps_fx=("Val", "匯率 FX_GBPUSD", "英鎊兌美元匯率", "；1 ADR＝1 股"),
    mu="百萬英鎊",
    gaap="IFRS（報表幣別英鎊；目標價以美元 ADR 計）",
    lede=lambda K: "基礎營收成長約 7%，AI 加價與替代大致相抵；目標價低於現價，是因為模型假設它回到對同業的歷史折價，終值也採保守算法。評等{rate}，但離放空界線不遠。".format(**K.V),
    thesis=_thesis,
    core="RELX 對同業的估值折價，會維持在現在的水準，還是回到過去五年的歷史中位？",
    rate_note=_rate_note,
    why=_why,
    evid="2026-10-22 交易更新（公司公告）：前九個月基礎營收成長 7%（Risk 8%、STM 6%、Legal 10%、Exhibitions 4%）。財務長稱 token 成本不到成本基礎 1%（Interested-party）。2026 年 22.5 億英鎊買回已完成，2027 年初再買 2.5 億英鎊。",
    risk=_risk,
    watch="FY2026 全年業績（2027-02-11）與每週換價。Legal 基礎營收成長連兩期低於 8%，歷史折價就有理由維持，評等應往放空修；維持兩位數，折價收斂的理由增加，評等往上修。另看 2027 年買回規模。",
    pend=["公司不揭露客戶或席位數、GenAI 占年度合約價值的比例與推論成本；客戶指數、年費溢價、暴露係數與 token 量為 Assumed。",
          "淨債務依 2025 年報的幣別拆分重估（美元約 38%、歐元約 56%）；2026 年 6 月發行 15 億歐元後的最新比例，要等下一份年報。",
          "英國 10 年期公債殖利率為 2026-12-04 的值，已逾期。",
          "RELX 與 Wolters Kluwer 只出半年報，相對倍數的歷史讀數只有 10 個半年點。同業 S&P Global、Verisk 有多季歷史營收被資料商少算一季，2026-12-24 已依 SEC 申報更正，讀數由 0.62 變 0.64，區間上緣由 0.94 變 0.71。"],
)
