# 美圖公司閱讀頁 v2.0 設定。文字中的模型數字一律以 K.s.N 讀 software_ai/meitu/dist 成品的儲存格並登錄來源格；
# 公司公告數字（付費用戶、MAU、1H26 營收）也取自成品 Hist／Q 頁（該頁逐列記公告出處，Verified）。


def _m(K, sh, prefix, col, nth=0, fig="命題", d=0, pct=False, sign=False):
    r = K.s.find(sh, prefix, nth) if sh not in ("In", "Q") else next(i for i in sorted(K.s.idx[sh]) if K.s.idx[sh][i].get("A") == prefix)
    v = K.s.N(fig, prefix.rstrip("（：") + f"（{sh}!{col}{r}）", sh, f"{col}{r}")
    if pct:
        return f"{v * 100:+.{d}f}%" if sign else f"{v * 100:.{d}f}%"
    return f"{v:,.{d}f}"


B = 1   # PL 頁情境 B 為第二個區塊


def _lede(K):
    return (f"付費訂閱用戶由 FY2024 末 {_m(K, 'Hist', '付費訂閱用戶合計', 'C', d=2)} 百萬增到 1H26 {_m(K, 'Hist', '付費訂閱用戶合計', 'F', d=2)} 百萬、核心經營利潤率 1H26 {_m(K, 'Q', 'em', 'F', d=1, pct=True)}；"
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
            "承重在三組輸入：生活場景付費率與 ARPPU 路徑 [Assumed]、營業費用率下降（營運槓桿）[Assumed]、歷史相對倍數（只有半年點、區間寬）[Derived]。")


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
    px_src="Yahoo Finance 日線收盤 1357.HK（markets/invest_map/data/closes_extra_20261221_b2.csv，寫入模型 In 頁現價；尚未接上 AI 軟體地圖每週換價）",
    px_foot="本批收盤檔 closes_extra_20261221_b2.csv，已寫入模型",
    lede=_lede,
    thesis=_thesis,
    core="付費訂閱用戶與 ARPPU 能否持續成長、海外 AI 生產力應用能否留住用戶，免費大模型工具會不會把影像生成商品化？",
    rate_note=lambda K: "上檔 {up}：現金流折現 {up_dcf}、同業比較 {up_cmp}，兩法方向相反；樂觀 {upA}（{rateA}）、基準 {upB}（{rateB}）、保守 {upC}（{rateC}）".format(**K.V) + ("；基準情境本身落在{rateB}，加權後的{rate}來自樂觀情境 25% 的權重".format(**K.V) if K.V["rateB"] != K.V["rate"] else "") + "。{nsens} 項敏感度中有 {nfl} 項改變評等，{fl_sum}。".format(**K.V),
    why=lambda K: (f"成長來自付費人數、不是漲價：付費用戶 FY2024 末 {_m(K, 'Hist', '付費訂閱用戶合計', 'C', fig='為什麼', d=1)} →1H26 {_m(K, 'Hist', '付費訂閱用戶合計', 'F', fig='為什麼', d=1)} 百萬，"
                   f"生活場景年 ARPPU FY2025 約 {_m(K, 'Hist', '生活場景應用年 ARPPU（FY2025', 'D', fig='為什麼', d=0)}、1H26 年化約 {_m(K, 'Hist', '生活場景應用年 ARPPU（1H26', 'D', fig='為什麼', d=0)} 人民幣，持平 [Derived]；"
                   f"核心經營利潤率由 FY2024 {_m(K, 'Hist', '核心經營利潤率', 'C', fig='為什麼', d=1, pct=True)} 升到 1H26 {_m(K, 'Q', 'em', 'F', fig='為什麼', d=1, pct=True)}。"
                   f"算力成本占影像與設計收入 FY2025 {_m(K, 'Hist', '算力成本占影像與設計收入', 'D', fig='為什麼', d=1, pct=True)}、情境 B 約 {_m(K, 'PL', '算力成本率', 'K', B, fig='為什麼', d=0, pct=True)}。"),
    evid=lambda K: (f"2026 中期業績（2026-08-26 公告，Verified）：營收 {_m(K, 'Q', 'rev', 'F', fig='證據', d=1)} 百萬人民幣、年增 {_m(K, 'Recon', '合併營收', 'D', 2, fig='證據', d=1, pct=True)}；"
                    f"影像與設計產品 {_m(K, 'Q', 'img', 'F', fig='證據', d=1)}、廣告 {_m(K, 'Q', 'ad', 'F', fig='證據', d=1)}（年增 {_m(K, 'Recon', '廣告', 'D', fig='證據', d=1, pct=True)}）；"
                    f"付費訂閱用戶 {_m(K, 'Hist', '付費訂閱用戶合計', 'F', fig='證據', d=2)} 百萬（生活場景 {_m(K, 'Hist', '付費訂閱用戶：生活場景', 'F', fig='證據', d=2)}、生產力 {_m(K, 'Hist', '付費訂閱用戶：生產力', 'F', fig='證據', d=2)}）。"),
    risk=lambda K: (f"免費大模型工具商品化：三情境同用保守情境的付費率與 ARPPU 路徑時，加權目標價降到 {_m(K, 'Sens', '三情境同受免費大模型工具商品化', 'D', fig='風險', d=2)} 港元（評等轉中立）；"
                    f"歷史相對倍數取低值時 {_m(K, 'Sens', '同業倍數相對調整', 'D', fig='風險', d=2)} 港元。"
                    f"阿里巴巴可換股債券（帳面 {_m(K, 'In', 'cb', 'E', fig='風險', d=0)} 百萬人民幣）列為有息負債。"),
    watch="2026 年度業績（約 2027-03 下旬）：生活場景付費率是否續升、生產力應用付費率是否回升（海外留存）、ARPPU 走勢、算力成本占收入比；豆包、即夢等免費工具的功能與定價變化；回購與股利。",
    scen_note=lambda K: (f"三情境只在訂閱與 AI 驅動分化：生活場景應用 MAU 年增、FY2032E 付費率、ARPPU 年增，生產力應用 MAU 年增與 FY2032E 付費率，以及算力成本率；"
                         f"FY2032E 付費訂閱用戶 A／B／C＝{_m(K, 'Val', '付費訂閱用戶合計 FY2032E', 'B', fig='情境', d=1)}／{_m(K, 'Val', '付費訂閱用戶合計 FY2032E', 'C', fig='情境', d=1)}／{_m(K, 'Val', '付費訂閱用戶合計 FY2032E', 'D', fig='情境', d=1)} 百萬。"
                         "同業比較腿按營收計算、三情境差距小，保守情境目標價大半來自該腿。"),
    pend=["公司不出季報，最新實績停在 1H26；兩類應用各自收入、海外收入金額、訂閱與非訂閱拆分未揭露（模型以 ARPPU 倍數拆分 [Interested-party]）。",
          "β 只取得 StockAnalysis 與 Yahoo Finance 同一口徑的 5 年 β（1.39），對恒生指數迴歸未找到；香港 10 年期無風險利率為 Trading Economics 單一來源。",
          "歷史相對倍數只有 10 個半年點，P/S 由本模型以市值 ÷ 近十二個月營收自算（StockAnalysis 的 P/S 欄對半年報公司不可用）；PSG 讀數不適用。"],
)
