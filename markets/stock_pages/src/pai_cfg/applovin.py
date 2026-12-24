# AppLovin 閱讀頁 v2.3 設定。模型數字一律以 K.s.N 讀 software_ai/applovin/dist 成品的儲存格並登錄來源格；公司公告數字在文字內標來源。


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


def _alt(K, fig="重點觀察"):
    v = _raw(K, "Val", "另一種算法：加權結果", "B", fig)
    return K.F(v), K.rating(K.U(v)), f"{K.U(v) * 100:+.1f}%".replace("-", "−")


def _flip(K):
    """情境 B 的 FY2027 AI 提升要到多少，加權目標價才回到評等分界（−25%）：以 Sens 高案與基準兩點線性內插。"""
    b, h = _raw(K, "In", "u0_B", "E"), _raw(K, "In", "u0_B", "F")
    t, th = K.tp, _sens(K, "u0_B", "高", "重點觀察")
    return b, b + (h - b) * (0.75 * K.px2 - t) / (th - t)


def _peer_need(K):
    """同業未來成長中位要降到多少，加權目標價才到中立門檻（同業比較與同業成長的平方根成反比）。"""
    g = _raw(K, "In", "pg_peer", "E")
    need = (0.75 * K.px2 - 0.5 * _raw(K, "Val", "DCF 目標價（情境加權", "B")) / 0.5
    return g, g * (_raw(K, "Val", "Comparable 目標價", "B") / need) ** 2


def _pe(K, fig="重點觀察"):
    """同業中位本益比 × 未來一年每股盈餘，替換同業比較那一半後的加權結果。"""
    v, w = _raw(K, "Val", "對照：相對倍數 1.00", "B", fig), _raw(K, "Val", "對照目標價：以相對倍數 1.00", "B", fig)
    return f"{v:,.0f}", K.F(w), K.rating(K.U(w))


def _rate_note(K):
    a, ar, au = _alt(K)
    b, f = _flip(K)
    t = "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}。".format(**K.V)
    t += (f"評等取決於方法。倍數配模型的 FY2027 年增 {_m(K, 'PL', '營收年增率', 'G', fig='重點觀察', d=0, pct=True)} 是 {K.V['tp']} 美元、{K.V['rate']}；"
          f"配近四季年增 {_m(K, 'Recon', '本公司 TTM 營收年增', 'B', fig='重點觀察', d=0, pct=True)} 是 {a} 美元、{ar}。")
    ps, pw, pr = _pe(K)
    t += (f"改用同業本益比，每股 {ps} 美元、加權 {pw} 美元、{pr}。" + (f"{K.V['rate']}靠的是營收倍數收斂與 {_m(K, 'Val', 'WACC', 'B', fig='重點觀察', d=0, pct=True)} 的折現率。" if pr != K.V["rate"] else ""))
    t += f"最弱的輸入是 FY2027 AI 提升 {b * 100:.2f}%，屬假設；" + (f"升到約 {f * 100:.1f}% 就離開放空。" if K.V["rate"] == "放空" else f"放空與中立的分界約在 {f * 100:.1f}%。")
    g, n = _peer_need(K)
    t += f"同業成長用近四季的 {g * 100:.1f}%，未來一年多半不低於它；要降到約 {n * 100:.1f}% 才到中立門檻。"
    return t


def _thesis(K):
    a, ar, au = _alt(K, "命題")
    return ("<b>一、營運的因果：</b>AppLovin 是行動應用廣告科技，按廣告計價，AI 推薦模型提高轉換率，對廣告層是增量。"
            "2026 年第三季安裝量只年增 2%、單次安裝淨收入年增 55%，前三季各為 −7% 與 +68%（公司 10-Q，2026-11-04），成長幾乎全部來自單價。"
            f"模型讓 FY2027 營收年增放慢到 {_m(K, 'PL', '營收年增率', 'G', d=1, pct=True)}，其中 AI 提升單次安裝淨收入 {_m(K, 'In', 'u0_B', 'E', d=2, pct=True)}、電商與連網電視等新垂直 {_m(K, 'In', 'e0_B', 'E', d=0, pct=True)}，兩項都是假設；"
            f"FY2027 營收約比第四季年化高 {(_raw(K, 'PL', '營收', 'G', '命題') / _raw(K, 'Recon', 'Q4 營收', 'B', '命題') / 4 - 1) * 100:.0f}%，FY2032 再降到 {_m(K, 'PL', '營收年增率', 'L', d=1, pct=True)}。營業利益率維持約 {_m(K, 'PL', '營業利益率', 'G', d=0, pct=True)}，與第三季實績 78%（公司 10-Q）相符。"
            "<br><b>二、市場怎麼定價，我們哪裡不同：</b>"
            f"現價要求 FY2027 營收再年增約 {_m(K, 'Recon', '現價要求的情境 B FY2027 營收年增', 'C', d=0, pct=True)}，和第三季的 55% 相當，而且之後幾年也高於模型。財報後的市場共識是年增 {_m(K, 'Recon', 'FY2027 營收年增：財報後共識', 'F', d=0, pct=True)}（媒體 2026-12-21 轉述），模型的 {_m(K, 'PL', '營收年增率', 'G', d=0, pct=True)} 已經比共識樂觀。我們沒有認定 AI 會侵蝕這家公司，"
            f"評等偏低來自兩件事：β {_m(K, 'Val', 'β（Blume', 'B', d=2)} 帶來 {_m(K, 'Val', 'WACC', 'B', d=1, pct=True)} 的折現率，以及成長放慢後倍數向同業收斂，相對倍數由現行的 {_m(K, 'Val', '本公司現行 P/S', 'B', d=2)} 倍降到 {_m(K, 'In', 'pe_rel', 'E', d=2)} 倍。"
            "<br><b>三、目標價：</b>"
            f"加權目標價 {K.V['tp']} 美元（{K.V['up']}）＝現金流折現 {K.V['dcf']}（{K.V['up_dcf']}）與同業比較 {K.V['cmp']}（{K.V['up_cmp']}）各半，評等{K.V['rate']}。"
            f"若同業比較改用近四季的高成長來決定倍數，加權結果是 {a} 美元（{au}，{ar}）。前一種讀法讓兩個方法看同一個未來，所以列為主結果；後一種代表市場願意繼續為過去一年的成長付價。")


C = dict(
    dir="software_ai",
    name='AppLovin',
    title='AppLovin',
    code='APP',
    tk='APP',
    un='美元',
    mu='百萬美元',
    gaap="美國 GAAP（調整後 EBITDA 為 Non-GAAP）",
    lede=lambda K: (f"單次安裝淨收入年增逾五成、營業利益率近八成，但安裝量幾乎沒有成長；模型假設 FY2027 營收年增放慢到 {_m(K, 'PL', '營收年增率', 'G', d=0, pct=True)}，在 {_m(K, 'Val', 'WACC', 'B', d=0, pct=True)} 的折現率下為{K.V['rate']}。倍數若改用近四季成長來定，是{_alt(K, '命題')[1]}；改用同業本益比，是{_pe(K, '命題')[2]}。"),
    thesis=_thesis,
    core="安裝量幾乎沒有成長之下，AI 推薦模型能把單次安裝淨收入拉高多少、維持多久？",
    rate_note=_rate_note,
    why=lambda K: (f"第三季安裝量只增 2%，單次安裝淨收入增 55%（公司 10-Q），成長全靠單價。模型讓 FY2027 營收年增放慢到 {_m(K, 'PL', '營收年增率', 'G', fig='為什麼', d=0, pct=True)}；"
                   f"β {_m(K, 'Val', 'β（Blume', 'B', fig='為什麼', d=2)} 使折現率偏高，相對倍數也由現行 {_m(K, 'Val', '本公司現行 P/S', 'B', fig='為什麼', d=2)} 倍降到 {_m(K, 'In', 'pe_rel', 'E', fig='為什麼', d=2)} 倍。"),
    evid="2026Q3 財報（2026-11-04）：營收 2,184.8 百萬美元、年增 55%，Q4 指引 2,365–2,395。2026-12-16 對 Criteo 提出每股 27.50 美元的要約，扣現金後約 12 億美元（公司 8-K），模型基準列 0。",
    risk=lambda K: (f"增速撐得比假設久：AI 提升取高案為 {_tp(K, 'u0_B', '高')}，安裝量取高案為 {_tp(K, 'ginst0', '高')}。β 取低案為 {_tp(K, 'beta', '低')}。"),
    watch="2026Q4 財報與 2027Q1 指引（預計 2027-02）：單次安裝淨收入年增若仍在四成以上，或 Q1 指引明顯高於 Q4，看空的理由就站不住；年增收斂到兩成以下、安裝量轉負，則支持看空。",
    scen_note="三情境只調 AI 提升、新垂直增量、分流與資料中心成本率；AI 提升三情境同幅上移，情境差距不變。",
    pend=["同業的 FY2027 共識成長只取得 Meta 與 Alphabet，PINS、TTD、RDDT、Unity 未取得；相對倍數的成長比在同業端仍用近四季中位，屬類比。Unity 第三季實績年增 32%（公司新聞稿，2026-11-05），所以補齊後中位多半不低於現用值，這是推論。",
          lambda K: f"財報後的 FY2027 共識只有媒體轉述：營收年增 {_m(K, 'Recon', 'FY2027 營收年增：財報後共識', 'F', fig='待補', d=0, pct=True)}、每股盈餘 {_m(K, 'Recon', 'FY2027 每股盈餘（US$）：財報後共識', 'F', fig='待補', d=2)} 美元（247wallst，2026-12-21），未載金額、樣本數與會計口徑；模型是 {_m(K, 'PL', '營收年增率', 'G', fig='待補', d=0, pct=True)} 與 {_m(K, 'Recon', 'FY2027 每股盈餘（US$）：財報後共識', 'D', fig='待補', d=2)} 美元，兩項都較高，FY2027 的上修沒有共識支持。",
          "Criteo 收購尚未完成，合併後的營收與成本未進模型。",
          "本版未做事前驗證；單位經濟變數在 In 頁自建，待改讀 unit_economics。",
          "集體訴訟損失未估、模型類債列 0；SEC 結案只有管理層口頭說法，未見主要文件。",
          "公司只揭露安裝量與單次安裝淨收入的年增率，沒有絕對值。"],
)
