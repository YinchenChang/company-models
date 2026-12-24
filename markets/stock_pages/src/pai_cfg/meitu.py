# 美圖公司閱讀頁 v2.1 設定。文字中的模型數字一律以 K.s.N 讀 software_ai/meitu/dist 成品的儲存格並登錄來源格；
# 公司公告數字（付費用戶、MAU、1H26 營收）也取自成品 Hist／Q 頁（該頁逐列記公告出處，Verified）。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False, sign=False):
    r = K.s.find(sh, prefix, nth) if sh not in ("In", "Q") else next(i for i in sorted(K.s.idx[sh]) if K.s.idx[sh][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    if pct:
        return f"{v * 100:+.{d}f}%" if sign else f"{v * 100:.{d}f}%"
    return f"{v:,.{d}f}"


B = 1   # PL 頁情境 B 為第二個區塊


def _sens(K, key, side, fig="重點觀察"):
    x = next(x for x in K.s.sens_rows if x["key"] == key and x["side"] == side)
    v = K.s.N(fig, f"敏感度 {key} {side}", "Sens", f"D{x['r']}")
    return f"{K.F(v)} 港元（{K.rating(K.U(v))}）"


def _find(K, text):
    x = next(x for x in K.s.sens_rows if text in x["label"])
    v = K.s.N("重點觀察", f"敏感度 {text}", "Sens", f"D{x['r']}")
    return f"{K.F(v)} 港元（{K.rating(K.U(v))}）"


def _rate_note(K):
    t = "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，{rate}只靠現金流折現撐著；樂觀 {upA}、基準 {upB}、保守 {upC}。".format(**K.V)
    t += (f"最弱的輸入是營業費用率由 1H26 約 46% 降到 FY2032 的 {_m(K, 'In', 'opx32', 'E', fig='重點觀察', d=0, pct=True)}，屬假設。只有費用率停在 46% 是 {_sens(K, 'opx32', '高')}；再加上訂閱走保守情境是 {_find(K, '營業費用率停在 46%')}。")
    return t + f"折現率用香港公債 {_m(K, 'Val', '無風險利率（香港', 'B', fig='重點觀察', d=2, pct=True)}，現金流是人民幣，改用中國公債 1.56% 是 {_sens(K, 'rf,cn', '低')}。"


def _lede(K):
    return (f"付費訂閱用戶由 FY2024 末 {_m(K, 'Hist', '付費訂閱用戶合計', 'C', d=2)} 百萬增到 2026 年 9 月底 {_m(K, 'In', 'q3_subs', 'E', d=2)} 百萬、核心經營利潤率 1H26 {_m(K, 'Q', 'em', 'F', d=1, pct=True)}；"
            f"現價只隱含 FY2028–FY2032 核心經營利潤率約 {_m(K, 'RevDCF', '現價隱含 FY2028', 'B', d=1, pct=True)}，模型情境 B 約 {_m(K, 'RevDCF', '模型情境 B FY2028', 'B', d=1, pct=True)}，合為{K.V['rate']}。")


def _thesis(K):
    ai = [_m(K, "Val", "AI 淨效果（毛利層", c, d=0) for c in "BCD"]
    return ("<b>一、與投資主題的契合：</b>美圖在本庫軟體地圖的「AI 原生應用與代理」次產業，AI 方向為受益——把 AI 修圖、AI 生成與海外 AI 生產力應用（開拍、美圖設計室、RoboNeo 等）做成付費功能，收入以訂閱為主。"
            f"可驗證的因果鏈是 付費率 → 付費用戶 → 影像與設計收入：生活場景應用付費率由 FY2024 {_m(K, 'Hist', '生活場景應用付費率', 'C', d=1, pct=True)} 升到 1H26 {_m(K, 'Hist', '生活場景應用付費率', 'F', d=1, pct=True)}（MAU 大致持平 {_m(K, 'Hist', '月活躍用戶：生活場景', 'C')}→{_m(K, 'Hist', '月活躍用戶：生活場景', 'F')} 百萬），"
            f"生產力應用 MAU 由 {_m(K, 'Hist', '月活躍用戶：生產力', 'C')} 增到 {_m(K, 'Hist', '月活躍用戶：生產力', 'F')} 百萬，但付費率由 FY2025 {_m(K, 'Hist', '生產力應用付費率', 'E', d=1, pct=True)} 降到 1H26 {_m(K, 'Hist', '生產力應用付費率', 'F', d=1, pct=True)}（新增用戶多在海外、尚未轉付費，留存待驗證）。"
            f"模型把 AI 對訂閱的貢獻明列：AI 帶動收入＝生產力應用收入＋生活場景付費率高於 FY2024 反事實的部分 [Assumed]，占影像與設計收入 FY2025 {_m(K, 'PL', 'AI 帶動收入占影像與設計收入', 'D', B, d=0, pct=True)}、FY2032E 情境 B {_m(K, 'PL', 'AI 帶動收入占影像與設計收入', 'K', B, d=0, pct=True)}；"
            f"扣算力成本後的 AI 淨效果（毛利層）FY2032E A／B／C＝{ai[0]}／{ai[1]}／{ai[2]} 百萬人民幣。三個核心問題（付費用戶與 ARPPU 能否續增、海外 AI 應用留存、豆包／通義／即夢等免費大模型工具是否把影像生成商品化）就是三情境的分化軸。"
            "<br><b>二、市場怎麼定價 vs 模型的營運現實：</b>"
            f"以 WACC {_m(K, 'Val', 'WACC', 'B', d=2, pct=True)} 反解，現價隱含 FY2028–FY2032 核心經營利潤率約 {_m(K, 'RevDCF', '現價隱含 FY2028', 'B', d=1, pct=True)}，"
            f"低於 1H26 實績 {_m(K, 'RevDCF', '對照：1H26 核心經營利潤率', 'B', d=1, pct=True)} 與 FY2025 {_m(K, 'RevDCF', '對照：FY2025 核心經營利潤率', 'B', d=1, pct=True)}；換成利潤率照模型、營收等比例縮小，現價相當於情境 B 營收的 {_m(K, 'RevDCF', '現價隱含 FY2028–FY2032 營收為情境 B 的幾倍', 'B', d=2)} 倍。"
            "也就是市場的定價接近「訂閱成長停下、利潤率回落」——這正是保守情境（免費工具商品化）的樣子 [推論]。"
            f"模型的營運現實：營業費用占營收由 FY2024 {_m(K, 'PL', '營業費用率', 'C', B, d=1, pct=True)} 降到 FY2025 {_m(K, 'PL', '營業費用率', 'D', B, d=1, pct=True)}（營運槓桿已發生，Verified 實績），FY2026E {_m(K, 'PL', '營業費用率', 'E', B, d=1, pct=True)} 延續 1H26 實績，情境 B 假設 FY2032E 降到 {_m(K, 'In', 'opx32', 'E', d=0, pct=True)} [Assumed]，"
            f"付費用戶 FY2032E {_m(K, 'Val', '付費訂閱用戶合計 FY2032E', 'C', d=1)} 百萬 [Assumed]。同業比較這一腿看法相反：美圖現行 P/S 是同業中位的 {_m(K, 'Val', '本公司現行倍數 ÷ 同業中位數', 'B', d=2)} 倍，高於歷史相對中位 {_m(K, 'Val', '相對倍數（歷史 PS 與 PSG 幾何平均', 'B', d=2)} 倍，同業比較目標價低於現價。"
            "<br><b>三、上檔：</b>"
            f"加權目標價 {K.V['tp']} 港元＝現金流折現 {K.V['dcf']}（{K.V['up_dcf']}）與同業比較 {K.V['cmp']}（{K.V['up_cmp']}）各半；"
            "買進只由現金流折現支撐，同業比較單獨看並不支持；承重在三組輸入：生活場景付費率與 ARPPU 路徑 [Assumed]、營業費用率下降（營運槓桿）[Assumed]、歷史相對倍數（只有半年點、區間寬）[Derived]。")


C = dict(
    dir="software_ai",
    name='美圖公司',
    title='美圖公司 Meitu',
    code='1357.HK',
    tk='1357.HK',
    un='港元',
    eps_fx=("Q", "fxh", "港元兌人民幣匯率"),
    mu="百萬人民幣",
    gaap="IFRS（持續經營，報表幣別人民幣；目標價以港元計）",
    lede=_lede,
    thesis=_thesis,
    core="付費訂閱用戶與 ARPPU 能否持續成長、海外 AI 生產力應用能否留住用戶，免費大模型工具會不會把影像生成商品化？",
    rate_note=_rate_note,
    why=lambda K: (f"成長主要來自付費人數：FY2024 末 {_m(K, 'Hist', '付費訂閱用戶合計', 'C', fig='為什麼', d=1)} 百萬增到 2026 年 9 月底 {_m(K, 'In', 'q3_subs', 'E', fig='為什麼', d=1)} 百萬；單價小幅上升，第三季換算約 197 元人民幣（收入為約數），1H26 約 {_m(K, 'Hist', '生活場景應用年 ARPPU（1H26', 'D', fig='為什麼', d=0)} 元。"
                   f"核心經營利潤率由 FY2024 {_m(K, 'Hist', '核心經營利潤率', 'C', fig='為什麼', d=0, pct=True)} 升到 1H26 {_m(K, 'Q', 'em', 'F', fig='為什麼', d=0, pct=True)}。"),
    evid=lambda K: (f"3Q26（投資者日 2026-10-26，TechNode、同花順轉述）：影像與設計收入年增 {_m(K, 'In', 'q3_g', 'E', fig='證據', d=1, pct=True)}，低於 1H26 的 {_m(K, 'Recon', '影像與設計產品', 'D', 1, fig='證據', d=1, pct=True)}；付費用戶單季增加 1.39 百萬。"
                    f"1H26（公司公告）：營收 {_m(K, 'Q', 'rev', 'F', fig='證據', d=0)} 百萬人民幣、年增 {_m(K, 'Recon', '合併營收', 'D', 2, fig='證據', d=1, pct=True)}。"),
    risk=lambda K: (f"免費大模型工具壓低付費率與單價：三情境同走保守路徑時是 {_find(K, '三情境同受免費大模型工具商品化')}。歷史相對倍數只有十個半年點，取低值時是 {_sens(K, 'rel_adj', '低', '風險')}。"),
    watch="2026 年度業績（約 2027-03 下旬）：付費用戶停在約 20 百萬、影像與設計收入年增掉到兩成以下，或營業費用率沒有低於 46%，買進的理由就不成立；付費率與單價同升、費用率續降則支持買進。另看海外生產力應用的付費率與免費工具的定價。",
    scen_note=lambda K: (f"三情境只在訂閱與 AI 驅動分化：生活場景應用 MAU 年增、FY2032E 付費率、ARPPU 年增，生產力應用 MAU 年增與 FY2032E 付費率，以及算力成本率；"
                         f"FY2032E 付費訂閱用戶 A／B／C＝{_m(K, 'Val', '付費訂閱用戶合計 FY2032E', 'B', fig='情境', d=1)}／{_m(K, 'Val', '付費訂閱用戶合計 FY2032E', 'C', fig='情境', d=1)}／{_m(K, 'Val', '付費訂閱用戶合計 FY2032E', 'D', fig='情境', d=1)} 百萬。"
                         "同業比較腿按營收計算、三情境差距小，保守情境目標價大半來自該腿。"),
    pend=["無風險利率用港債、現金流用人民幣，兩者幣別不同；港股共用同一規則，本頁把中國公債的結果並列。",
          "公司不出季報，財務報表實績到 1H26；3Q26 只有投資者日披露的影像與設計收入年增與付費用戶，取自媒體轉述，原始簡報未取得；兩類應用各自收入、海外收入金額、訂閱與非訂閱拆分未揭露（模型以 ARPPU 倍數拆分 [Interested-party]）。",
          "β 只取得 StockAnalysis 與 Yahoo Finance 同一口徑的 5 年 β（1.39），對恒生指數迴歸未找到；香港 10 年期無風險利率為 Trading Economics 單一來源。",
          "歷史相對倍數只有 10 個半年點，P/S 由本模型以市值 ÷ 近十二個月營收自算（StockAnalysis 的 P/S 欄對半年報公司不可用）；PSG 讀數不適用。"],
)
