# Spotify 閱讀頁 v2.1 設定。模型數字一律以 K.s.N 讀 software_ai/spotify/dist 成品的儲存格並登錄來源格；公司公告數字在文字內標來源。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False, sign=False):
    r = K.s.find(sh, prefix, nth) if sh != "In" else next(i for i in sorted(K.s.idx[sh]) if K.s.idx[sh][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    if pct:
        return f"{v * 100:+.{d}f}%" if sign else f"{v * 100:.{d}f}%"
    return f"{v:,.{d}f}"


def _raw(K, sh, prefix, col, fig="重點觀察"):
    r = K.s.find(sh, prefix, 0) if sh != "In" else next(i for i in sorted(K.s.idx[sh]) if K.s.idx[sh][i].get("A") == prefix)
    return K.s.N(fig, prefix + f"（{sh}!{col}{r}）", sh, f"{col}{r}")


def _sens(K, key, side, fig="風險"):
    x = next(x for x in K.s.sens_rows if x["key"] == key and x["side"] == side)
    return K.s.N(fig, f"敏感度 {key} {side}", "Sens", f"D{x['r']}")


def _tp(K, key, side, fig="風險"):
    v = _sens(K, key, side, fig)
    return f"{K.F(v)} 美元（{K.rating(K.U(v))}）"


PCT = dict(d=1, pct=True)


def _rate_note(K):
    t = "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法都遠低於現價；樂觀 {upA}、保守 {upC}。".format(**K.V)
    return t + (f"最弱的輸入是相對倍數 {_m(K, 'Val', '相對倍數（', 'B', fig='重點觀察', d=2)} 倍，由歷史推得，窗口含 2021–2024 虧損期；只取獲利期是 {_tp(K, 'rel_adj,prof', '高', '重點觀察')}。"
                f"公司 2030 目標全部達成是 {_tp(K, 'tgt2030', '高', '重點觀察')}；目標達成又只取獲利期倍數，才到 {_tp(K, 'tgt2030,prof', '高', '重點觀察')}。")


def _thesis(K):
    return ("<b>一、營運的因果：</b>Premium 營收＝訂閱數乘 ARPU，營收成本以音樂版稅為主，約占營收五成六（由公司支付金額推得）。"
            "AI 對 Spotify 有兩個方向：AI 音樂讓曲目供給暴增，若播放能導向低費率或自有內容，版稅占營收會下降；同一股力量也可能稀釋平台內容，讓使用時間被 YouTube 與短影音分走。"
            f"模型把這兩股力量都放進情境，但影響不大，評等不是由 AI 決定。模型讓營收年增由 FY2027 {_m(K, 'PL', '營收年增率', 'G', **PCT)} 放慢到 FY2032 {_m(K, 'PL', '營收年增率', 'L', **PCT)}，營業利益率由 {_m(K, 'PL', '營業利益率', 'G', 3, **PCT)} 升到 {_m(K, 'PL', '營業利益率', 'L', 3, **PCT)}。"
            "<br><b>二、市場怎麼定價，我們哪裡不同：</b>"
            f"WACC {_m(K, 'Val', 'WACC', 'B', **PCT)}（歐元現金流，用德國 10 年期公債）下，現價隱含 FY2028–FY2032 營業利益率約 {_m(K, 'RevDCF', '現價隱含 FY2028', 'B', d=0, pct=True)}，模型情境 B 平均 {_m(K, 'RevDCF', '模型情境 B FY2028', 'B', d=0, pct=True)}。"
            f"公司在 2026-05-21 投資人日給的 2030 目標是營收年複合成長 mid-teens、營業利益率高於 20%、毛利率 35%–40%（公司說法，有立場）；模型 FY2030 樂觀情境的營業利益率是 {_m(K, 'Recon', '營業利益率 FY2030E', 'B', **PCT)}、基準 {_m(K, 'Recon', '營業利益率 FY2030E', 'C', **PCT)}。"
            f"就算目標全部達成，加權目標價也只有 {_tp(K, 'tgt2030', '高', '命題')}，仍低於現價，所以分歧不在公司做不做得到目標，而在市場付的價格已經超過目標。"
            f"同業比較方面，現價的 P/S 約等於同業中位，過去 20 季的中位只有同業的 {_m(K, 'Val', 'PS 讀數', 'B', d=2)} 倍。"
            "<br><b>三、目標價：</b>"
            f"加權目標價 {K.V['tp']} 美元（{K.V['up']}）＝現金流折現 {K.V['dcf']}（{K.V['up_dcf']}）與同業比較 {K.V['cmp']}（{K.V['up_cmp']}）各半，評等{K.V['rate']}。")


C = dict(
    dir="software_ai",
    name='Spotify',
    title='Spotify',
    code='SPOT',
    tk='SPOT',
    un='美元',
    mu="百萬歐元",
    gaap="IFRS（歐元報表；每股價值以現價日 EURUSD 換成美元）",
    eps_fx=("In", "fx", "歐元兌美元匯率"),
    fy="會計年度＝曆年（FY2026＝2026 年 1 月至 12 月；FY2026E＝前三季實績＋第四季預測）。",
    lede=lambda K: ("兩個算法都遠低於現價：現金流折現 {dcf} 美元（{up_dcf}），同業比較 {cmp} 美元（{up_cmp}）。".format(**K.V)
                    + f"公司 2030 目標全部達成時，加權目標價也只有 {_tp(K, 'tgt2030', '高', '命題')}；現價需要更高的利益率，或市場長期給它接近同業的倍數。"),
    thesis=_thesis,
    core="Premium 訂閱數與漲價能否續增、毛利率能否擴張：AI 音樂供給讓版稅占比下降，還是稀釋平台內容與使用時間？",
    rate_note=_rate_note,
    why=lambda K: (f"模型讓營收年增由 FY2027 {_m(K, 'PL', '營收年增率', 'G', fig='為什麼', d=0, pct=True)} 放慢到 FY2032 {_m(K, 'PL', '營收年增率', 'L', fig='為什麼', d=0, pct=True)}、營業利益率升到 {_m(K, 'PL', '營業利益率', 'L', 3, fig='為什麼', d=0, pct=True)}；現價隱含的長期營業利益率約 {_m(K, 'RevDCF', '現價隱含 FY2028', 'B', fig='為什麼', d=0, pct=True)}，遠高於公司 2030 目標的 20%。"),
    evid="2026Q3 股東更新：營收 4,969 百萬歐元、毛利率 33.0%、Premium 訂閱數 306 百萬；Q4 指引營收約 52 億歐元、毛利率 33.8%。投資人日（2026-05-21）2030 目標：營收年複合成長 mid-teens、營業利益率高於 20%、毛利率 35%–40%（公司說法）。",
    risk=lambda K: (f"看空最怕市場長期給它接近同業的倍數：維持現行相對倍數時是 {_tp(K, 'rel_adj,now', '高')}；成長、利潤率取高值且 β 取低值時是 {_tp(K, 'all_bull', '高')}。現金流折現的終值假設再投資不創造價值，對輕資產公司偏保守；改成不扣再投資是 {_tp(K, 'tv_reinv', '低')}，再加上 2030 目標全部達成是 {_tp(K, 'tgt2030,noreinv', '高')}。反方向，改用美國公債利率時是 {_tp(K, 'rf_us', '低')}。"),
    watch="2027-02 的第四季財報：訂閱數若超過指引 316 百萬、毛利率高於 33.8%，且 2027 年營收年增仍在 15% 以上，代表 2030 目標可能提前達成，放空的理由會變弱；訂閱淨增放慢或毛利率停滯則支持放空。另看唱片公司新合約。",
    scen_note="三情境只在三組輸入分化：廣告 ARPU 年增（FY2027 +6%／+2%／−2%）、AI 內容稀釋與競爭對訂閱數與 ARPU 年增的侵蝕（每年各 0／0.5／1.5 個百分點）、版稅占營收每年下降（0.6／0.3／0 個百分點）。同業比較腿按目標時點近四季營收計算，三情境差距小；分化主要出現在現金流折現。",
    seg_skip_empty=True,
    seg_note="分部營收為公司報告的 Premium（訂閱）與 Ad-Supported（廣告）。公司 2026-01-01 起重編分部（部分營收由廣告移到 Premium）；FY2025A 起為重編後口徑，FY2023A–FY2024A 為重編前口徑（重編只搬移約 7–15 百萬歐元／季）。",
    pend=["公司 2030 目標沒有寫明起算年，模型以 FY2025 起算；目標以固定匯率計，模型不預測匯率。",
          "音樂版稅金額與占比未揭露：只有「2025 年支付超過 110 億美元」的說法，版稅占營收由此推得（下限），只影響版稅與其他成本的切分。",
          "AI 生成曲目的播放占比與版稅費率未揭露：版稅占比下降速度與侵蝕幅度為 [Assumed]。",
          "同業名單缺騰訊音樂、環球音樂、華納音樂、Sirius XM（收盤檔沒有）。Spotify 報表為歐元：歷史相對倍數的近四季營收成長已以季末匯率換回歐元計（11.5%；美元序列為 7.8%）。",
          "待判斷：歷史相對倍數窗口含 2021–2024 虧損期；公司已穩定獲利，只取獲利期（2024-03 以後 11 季）的讀數列為敏感度，主表仍用 20 季窗口（共用方法）。"],
)
